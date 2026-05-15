import pandas as pd
import os
import win32com.client
import shutil
import argparse
import logging
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime, date
import re
import calendar

# 配置日志(仅输出到控制台)
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# 硬编码字段映射
def get_field_mapping():
    # 直接返回字段映射，不再依赖配置文件
    return {
        '证书单位': '客户名称',
        '证书单位地址': '联络信息',
        '样品名称': '器具名称',
        '型号规格': '型号/规格',
        '出厂编号': '出厂编号',
        '制作厂名': '制造单位',
        '检验地点': '地点',
        '检测日期': '校准/检定日期'
    }

# 读取Excel文件
def read_excel_data(excel_file, sheet_name=None):
    try:
        # 确保使用绝对路径
        excel_file = os.path.abspath(excel_file)
        logger.info(f"尝试读取Excel文件: {excel_file}")
        logger.info(f"文件是否存在: {os.path.exists(excel_file)}")
        logger.info(f"文件路径是否为绝对路径: {os.path.isabs(excel_file)}")
        
        # 检查文件扩展名
        ext = os.path.splitext(excel_file)[1].lower()
        logger.info(f"文件扩展名: {ext}")
        
        # 根据文件扩展名选择合适的引擎
        if ext == '.xlsx':
            engines = ['openpyxl']
        elif ext == '.xls':
            engines = ['xlrd']
        else:
            engines = ['openpyxl', 'xlrd']
        
        df = None
        
        for engine in engines:
            try:
                logger.info(f"尝试使用{engine}引擎读取Excel文件")
                # 禁用引擎参数，让pandas自动选择
                if sheet_name:
                    df = pd.read_excel(excel_file, sheet_name=sheet_name)
                else:
                    # 尝试读取第一个工作表
                    df = pd.read_excel(excel_file)
                logger.info(f"成功读取Excel文件")
                break
            except Exception as e:
                logger.warning(f"读取Excel文件时出错: {e}")
                continue
        
        if df is None:
            logger.error("无法读取Excel文件")
            return None
        
        # 去除列名中的空格
        df.columns = [col.strip() for col in df.columns]
        logger.info(f"成功读取Excel文件，共{len(df)}条记录")
        logger.info(f"Excel列名: {list(df.columns)}")
        return df
    except Exception as e:
        logger.error(f"读取Excel文件时出错: {e}")
        import traceback
        logger.error(traceback.format_exc())
        return None

# 复制QIS内页文件
def copy_qis_inner_pages(matched_file_dir, output_dir, copied_dirs):
    """
    复制指定目录下的QIS内页文件到输出目录
    matched_file_dir: 匹配到的Word文件所在目录
    copied_dirs: 已复制过的目录集合，用于避免重复复制
    """
    logger.info(f"开始查找QIS内页文件，源目录: {matched_file_dir}")
    
    matched_file_dir = os.path.abspath(matched_file_dir)
    output_dir = os.path.abspath(output_dir)
    
    qis_files_copied = []
    
    # 检查该目录是否已经复制过
    if matched_file_dir in copied_dirs:
        logger.info(f"目录 {matched_file_dir} 已经复制过QIS内页，跳过")
        return qis_files_copied
    
    # 查找该目录下的QIS内页文件
    if os.path.exists(matched_file_dir):
        for file in os.listdir(matched_file_dir):
            if file.endswith(('.doc', '.docx')) and 'QIS内页' in file:
                src_file = os.path.join(matched_file_dir, file)
                dest_file = os.path.join(output_dir, file)
                
                logger.info(f"复制QIS内页文件: {src_file} -> {dest_file}")
                try:
                    shutil.copy2(src_file, dest_file)
                    qis_files_copied.append(dest_file)
                    logger.info(f"成功复制QIS内页文件: {file}")
                except Exception as e:
                    logger.error(f"复制QIS内页文件失败: {e}")
    
    # 标记该目录已处理
    copied_dirs.add(matched_file_dir)
    
    return qis_files_copied

# 查找匹配的Word文件（支持递归查找子目录）
def find_matching_word_file(folder_path, sample_name, default_template_name="通用原始记录"):
    """
    在指定文件夹及其子目录中查找与样品名称匹配度最高的Word文件
    优先查找包含"原始记录"的文件，如果没有找到则使用通用原始记录
    子目录文件名也根据"样品名称"来命名
    """
    logger.info(f"开始在文件夹及其子目录 {folder_path} 中查找匹配的Word文件")
    logger.info(f"样品名称: {sample_name}")
    
    # 确保使用绝对路径
    folder_path = os.path.abspath(folder_path)
    
    if not os.path.exists(folder_path):
        logger.error(f"文件夹不存在: {folder_path}")
        return None
    
    # 递归获取文件夹及所有子文件夹中的Word文件
    word_files_with_paths = []
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            if file.endswith(('.doc', '.docx')):
                full_path = os.path.join(root, file)
                word_files_with_paths.append(full_path)
    
    logger.info(f"找到 {len(word_files_with_paths)} 个Word文件")
    
    if not word_files_with_paths:
        logger.warning("文件夹中没有找到Word文件")
        return None
    
    # 查找包含"原始记录"的文件
    original_record_files = [f for f in word_files_with_paths if '原始记录' in os.path.basename(f)]
    logger.info(f"包含'原始记录'的文件: {[os.path.basename(f) for f in original_record_files]}")
    
    if not original_record_files:
        # 如果没有找到包含"原始记录"的文件，查找通用原始记录
        logger.warning("没有找到包含'原始记录'的文件，尝试查找通用原始记录")
        for file in word_files_with_paths:
            if default_template_name in os.path.basename(file):
                logger.info(f"找到通用原始记录文件: {file}")
                return file
        
        logger.error("未找到通用原始记录文件")
        return None
    
    # 如果只有一个包含"原始记录"的文件，直接返回
    if len(original_record_files) == 1:
        logger.info(f"找到唯一的原始记录文件: {original_record_files[0]}")
        return original_record_files[0]
    
    # 如果有多个包含"原始记录"的文件，根据样品名称进行匹配
    logger.info(f"找到 {len(original_record_files)} 个原始记录文件，开始匹配样品名称")
    
    # 计算匹配度
    best_match = None
    best_score = 0
    
    sample_name_clean = sample_name.strip()
    
    for file_path in original_record_files:
        # 获取文件名（不含路径和扩展名）
        file_name = os.path.basename(file_path)
        file_name_without_ext = os.path.splitext(file_name)[0]
        
        # 计算匹配分数：样品名称中的字符在文件名中出现的次数
        score = 0
        
        # 检查样品名称的每个字符是否在文件名中
        for char in sample_name_clean:
            if char in file_name_without_ext:
                score += 1
        
        # 额外的分数：如果样品名称作为一个整体出现在文件名中
        if sample_name_clean in file_name_without_ext:
            score += 10  # 给予额外分数
        
        # 额外的分数：如果文件名包含样品名称的主要部分（去除特殊字符后）
        sample_name_keywords = [kw for kw in sample_name_clean.split() if len(kw) > 1]
        for keyword in sample_name_keywords:
            if keyword in file_name_without_ext:
                score += 5  # 关键字匹配给予额外分数
        
        logger.info(f"文件 {file_name} 与样品名称 '{sample_name_clean}' 的匹配分数: {score}")
        
        if score > best_score:
            best_score = score
            best_match = file_path
    
    if best_match:
        logger.info(f"最佳匹配文件: {best_match}, 分数: {best_score}")
        return best_match
    else:
        # 如果没有找到匹配的，返回第一个原始记录文件
        logger.warning("没有找到匹配的原始记录文件，使用第一个")
        return original_record_files[0]

# 处理检验地点，去除"_永嘉路"
def process_location(location):
    if isinstance(location, str) and '_永嘉路' in location:
        return location.replace('_永嘉路', '')
    return location

# 检测Office和WPS的安装情况
def detect_office_app():
    logger.info("开始检测Office和WPS应用")
    try:
        # 尝试启动Office Word
        logger.info("尝试启动Office Word")
        word = win32com.client.Dispatch("Word.Application")
        logger.info("成功启动Office Word")
        word.Quit()
        logger.info("选择使用Office Word")
        return "Word.Application"
    except Exception as e:
        logger.warning(f"Office Word未安装或无法启动: {e}")
        try:
            # 尝试启动WPS Word
            logger.info("尝试启动WPS Word")
            word = win32com.client.Dispatch("KWPS.Application")
            logger.info("成功启动WPS Word")
            word.Quit()
            logger.info("选择使用WPS Word")
            return "KWPS.Application"
        except Exception as e:
            logger.error(f"WPS Word也未安装或无法启动: {e}")
            return None

# 从文件夹填充Word文档（根据样品名称自动匹配Word文件）
def fill_word_document_from_folder(folder_path, data, field_mapping, output_dir, copy_qis=False):
    """
    从指定文件夹中根据Excel记录的样品名称匹配对应的Word文件并填充数据
    """
    word = None
    doc = None
    copied_dirs = set()  # 记录已复制QIS内页的目录
    all_output_files = []  # 所有输出文件（包括QIS内页）
    try:
        # 确保使用绝对路径
        folder_path = os.path.abspath(folder_path)
        output_dir = os.path.abspath(output_dir)
        logger.info(f"尝试处理Word文件夹: {folder_path}")
        logger.info(f"文件夹是否存在: {os.path.exists(folder_path)}")
        logger.info(f"输出目录: {output_dir}")
        
        # 检测并启动Word应用
        word_app = detect_office_app()
        if not word_app:
            logger.error("未找到Office或WPS Word应用")
            return False, None
        
        logger.info(f"使用{word_app}启动Word应用")
        word = win32com.client.Dispatch(word_app)
        word.Visible = False  # 设置为不可见，提高效率
        logger.info("Word应用启动成功")
        
        output_files = []
        
        # 为每条记录生成一个单独的文档
        total = len(data)
        logger.info(f"共需处理{total}条记录")
        for index, row in data.iterrows():
            logger.info(f"处理第{index+1}条记录")
            
            # 获取样品名称用于匹配Word文件
            sample_name = None
            for col in row.index:
                if col.strip() == '样品名称':
                    sample_name = str(row[col]).strip()
                    break
            
            if not sample_name or pd.isna(sample_name):
                logger.warning(f"第{index+1}条记录没有样品名称，跳过")
                continue
            
            # 查找匹配的Word文件
            matched_word_file = find_matching_word_file(folder_path, sample_name)
            if not matched_word_file:
                logger.warning(f"未找到与样品名称 '{sample_name}' 匹配的Word文件，跳过")
                continue
            
            logger.info(f"匹配到的Word文件: {matched_word_file}")
            
            try:
                # 打开新的文档实例
                logger.info(f"尝试打开Word文档: {matched_word_file}")
                doc = word.Documents.Open(matched_word_file)
                logger.info("Word文档打开成功")
                
                # 打印文档内容，便于调试
                logger.info("文档前30个段落:")
                for i in range(1, min(31, doc.Paragraphs.Count + 1)):
                    para = doc.Paragraphs(i)
                    para_text = para.Range.Text.strip()
                    if para_text:
                        logger.info(f"段落{i}: '{para_text}'")
                
                # 遍历字段对应关系
                for excel_field, word_field in field_mapping.items():
                    # 尝试匹配带空格和不带空格的列名
                    matched_field = None
                    for col in row.index:
                        if col.strip() == excel_field.strip():
                            matched_field = col
                            break
                    
                    if matched_field:
                        value = row[matched_field]
                        
                        # 特殊处理检验地点
                        if excel_field.strip() == '检验地点':
                            value = process_location(value)
                        
                        # 特殊处理日期
                        if excel_field.strip() == '检测日期' and pd.notna(value):
                            if isinstance(value, pd.Timestamp):
                                # 格式化为"年 月 日"格式，保留年月日字符
                                year = value.strftime('%Y')
                                month = value.strftime('%m')
                                day = value.strftime('%d')
                                value = f"{year}年{month}月{day}日"
                        
                        replace_text = str(value) if pd.notna(value) else ''
                        logger.info(f"准备填写: {word_field} = {replace_text}")
                        
                        # 查找字段名所在的段落
                        found = False
                        for i in range(1, doc.Paragraphs.Count + 1):
                            para = doc.Paragraphs(i)
                            para_text = para.Range.Text.strip()
                            
                            # 使用更灵活的匹配方式
                            if word_field in para_text or word_field.strip() in para_text:
                                logger.info(f"找到字段 '{word_field}' 在段落 {i}: '{para_text}'")
                                
                                # 在字段名的下一个段落中插入值
                                if i < doc.Paragraphs.Count:
                                    next_para = doc.Paragraphs(i + 1)
                                    next_para.Range.Text = replace_text
                                    # 设置日期字段右对齐
                                    if excel_field.strip() == '检测日期':
                                        next_para.Format.Alignment = 2  # 2表示右对齐
                                    logger.info(f"在段落 {i+1} 中插入值: {replace_text}")
                                found = True
                                break
                        
                        if not found:
                            # 尝试更广泛的匹配
                            for i in range(1, doc.Paragraphs.Count + 1):
                                para = doc.Paragraphs(i)
                                para_text = para.Range.Text.strip()
                                
                                # 检查字段名的关键字
                                if any(keyword in para_text for keyword in [word_field, word_field.strip()]):
                                    logger.info(f"找到字段 '{word_field}' 在段落 {i}: '{para_text}'")
                                    
                                    # 在字段名的下一个段落中插入值
                                    if i < doc.Paragraphs.Count:
                                        next_para = doc.Paragraphs(i + 1)
                                        next_para.Range.Text = replace_text
                                        # 设置日期字段右对齐
                                        if excel_field.strip() == '检测日期':
                                            next_para.Format.Alignment = 2  # 2表示右对齐
                                        logger.info(f"在段落 {i+1} 中插入值: {replace_text}")
                                    found = True
                                    break
                        
                        if not found:
                            logger.warning(f"未找到字段: {word_field}")
                    else:
                        logger.warning(f"Excel中未找到字段: {excel_field}")
                
                # 获取序号和样品名称用于文件命名
                serial_num = str(index + 1).zfill(2)
                
                sample_name = None
                for col in row.index:
                    if col.strip() == '样品名称':
                        sample_name = str(row[col]).strip()
                        break
                
                if not sample_name or pd.isna(sample_name):
                    sample_name = "未知样品"
                
                # 清理文件名中的非法字符
                sample_name_clean = "".join(c for c in sample_name if c not in r'<>:"/\|?*')
                
                source_file_name = os.path.splitext(os.path.basename(matched_word_file))[0]
                
                # 保存文档，输出到Excel目录下，命名为"序号"_"样品名称"_"源文件名".docx
                output_file = os.path.join(output_dir, f"{serial_num}_{sample_name_clean}_{source_file_name}.docx")
                output_file = os.path.abspath(output_file)
                logger.info(f"尝试保存文档为: {output_file}")
                doc.SaveAs(output_file, FileFormat=16)  # 16 = wdFormatXMLDocument (.docx)
                logger.info(f"文档已保存为: {output_file}")
                output_files.append(output_file)
                all_output_files.append(output_file)
                
                # 如果需要复制QIS内页，则复制匹配到的Word文件同目录下的QIS内页
                if copy_qis:
                    matched_dir = os.path.dirname(matched_word_file)
                    qis_files = copy_qis_inner_pages(matched_dir, output_dir, copied_dirs)
                    all_output_files.extend(qis_files)
                    if qis_files:
                        logger.info(f"从目录 {matched_dir} 复制QIS内页文件: {qis_files}")
                
                # 关闭当前文档
                doc.Close()
                doc = None
                logger.info("文档关闭成功")
            except Exception as e:
                logger.error(f"处理记录时出错: {e}")
                import traceback
                logger.error(traceback.format_exc())
                # 确保关闭文档
                if doc:
                    try:
                        doc.Close(False)
                        doc = None
                    except:
                        pass
                continue
        
        # 关闭Word应用
        word.Quit()
        word = None
        logger.info("Word应用关闭成功")
        
        return True, all_output_files
        
    except Exception as e:
        logger.error(f"填写Word文档时出错: {e}")
        import traceback
        logger.error(traceback.format_exc())
        # 确保关闭Word应用
        try:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()
        except Exception as close_error:
            logger.error(f"关闭Word应用时出错: {close_error}")
        return False, None

# 填写Word文档
def fill_word_document(word_file, data, field_mapping, output_dir):
    word = None
    doc = None
    try:
        # 确保使用绝对路径
        word_file = os.path.abspath(word_file)
        output_dir = os.path.abspath(output_dir)
        logger.info(f"尝试处理Word文件: {word_file}")
        logger.info(f"文件是否存在: {os.path.exists(word_file)}")
        logger.info(f"输出目录: {output_dir}")
        
        # 检测并启动Word应用
        word_app = detect_office_app()
        if not word_app:
            logger.error("未找到Office或WPS Word应用")
            return False, None
        
        logger.info(f"使用{word_app}启动Word应用")
        word = win32com.client.Dispatch(word_app)
        word.Visible = False  # 设置为不可见，提高效率
        logger.info("Word应用启动成功")
        
        output_files = []
        
        # 为每条记录生成一个单独的文档
        total = len(data)
        logger.info(f"共需处理{total}条记录")
        for index, row in data.iterrows():
            logger.info(f"处理第{index+1}条记录")
            
            try:
                # 打开新的文档实例
                logger.info(f"尝试打开Word文档: {word_file}")
                doc = word.Documents.Open(word_file)
                logger.info("Word文档打开成功")
                
                # 打印文档内容，便于调试
                logger.info("文档前30个段落:")
                for i in range(1, min(31, doc.Paragraphs.Count + 1)):
                    para = doc.Paragraphs(i)
                    para_text = para.Range.Text.strip()
                    if para_text:
                        logger.info(f"段落{i}: '{para_text}'")
                
                # 遍历字段对应关系
                for excel_field, word_field in field_mapping.items():
                    # 尝试匹配带空格和不带空格的列名
                    matched_field = None
                    for col in row.index:
                        if col.strip() == excel_field.strip():
                            matched_field = col
                            break
                    
                    if matched_field:
                        value = row[matched_field]
                        
                        # 特殊处理检验地点
                        if excel_field.strip() == '检验地点':
                            value = process_location(value)
                        
                        # 特殊处理日期
                        if excel_field.strip() == '检测日期' and pd.notna(value):
                            if isinstance(value, pd.Timestamp):
                                # 格式化为"年 月 日"格式，保留年月日字符
                                year = value.strftime('%Y')
                                month = value.strftime('%m')
                                day = value.strftime('%d')
                                value = f"{year}年{month}月{day}日"
                        
                        replace_text = str(value) if pd.notna(value) else ''
                        logger.info(f"准备填写: {word_field} = {replace_text}")
                        
                        # 查找字段名所在的段落
                        found = False
                        for i in range(1, doc.Paragraphs.Count + 1):
                            para = doc.Paragraphs(i)
                            para_text = para.Range.Text.strip()
                            
                            # 使用更灵活的匹配方式
                            if word_field in para_text or word_field.strip() in para_text:
                                logger.info(f"找到字段 '{word_field}' 在段落 {i}: '{para_text}'")
                                
                                # 在字段名的下一个段落中插入值
                                if i < doc.Paragraphs.Count:
                                    next_para = doc.Paragraphs(i + 1)
                                    next_para.Range.Text = replace_text
                                    # 设置日期字段右对齐
                                    if excel_field.strip() == '检测日期':
                                        next_para.Format.Alignment = 2  # 2表示右对齐
                                    logger.info(f"在段落 {i+1} 中插入值: {replace_text}")
                                found = True
                                break
                        
                        if not found:
                            # 尝试更广泛的匹配
                            for i in range(1, doc.Paragraphs.Count + 1):
                                para = doc.Paragraphs(i)
                                para_text = para.Range.Text.strip()
                                
                                # 检查字段名的关键字
                                if any(keyword in para_text for keyword in [word_field, word_field.strip()]):
                                    logger.info(f"找到字段 '{word_field}' 在段落 {i}: '{para_text}'")
                                    
                                    # 在字段名的下一个段落中插入值
                                    if i < doc.Paragraphs.Count:
                                        next_para = doc.Paragraphs(i + 1)
                                        next_para.Range.Text = replace_text
                                        # 设置日期字段右对齐
                                        if excel_field.strip() == '检测日期':
                                            next_para.Format.Alignment = 2  # 2表示右对齐
                                        logger.info(f"在段落 {i+1} 中插入值: {replace_text}")
                                    found = True
                                    break
                        
                        if not found:
                            logger.warning(f"未找到字段: {word_field}")
                    else:
                        logger.warning(f"Excel中未找到字段: {excel_field}")
                
                # 获取序号和样品名称用于文件命名
                serial_num = str(index + 1).zfill(2)
                
                sample_name = None
                for col in row.index:
                    if col.strip() == '样品名称':
                        sample_name = str(row[col]).strip()
                        break
                
                if not sample_name or pd.isna(sample_name):
                    sample_name = "未知样品"
                
                # 清理文件名中的非法字符
                sample_name_clean = "".join(c for c in sample_name if c not in r'<>:"/\|?*')
                
                source_file_name = os.path.splitext(os.path.basename(word_file))[0]
                
                # 保存文档，输出到Excel目录下，命名为"序号"_"样品名称"_"源文件名".docx
                output_file = os.path.join(output_dir, f"{serial_num}_{sample_name_clean}_{source_file_name}.docx")
                output_file = os.path.abspath(output_file)
                logger.info(f"尝试保存文档为: {output_file}")
                doc.SaveAs(output_file, FileFormat=16)  # 16 = wdFormatXMLDocument (.docx)
                logger.info(f"文档已保存为: {output_file}")
                output_files.append(output_file)
                
                # 关闭当前文档
                doc.Close()
                doc = None
                logger.info("文档关闭成功")
            except Exception as e:
                logger.error(f"处理记录时出错: {e}")
                import traceback
                logger.error(traceback.format_exc())
                # 确保关闭文档
                if doc:
                    try:
                        doc.Close(False)
                        doc = None
                    except:
                        pass
                continue
        
        # 关闭Word应用
        word.Quit()
        word = None
        logger.info("Word应用关闭成功")
        
        return True, output_files
        
    except Exception as e:
        logger.error(f"填写Word文档时出错: {e}")
        import traceback
        logger.error(traceback.format_exc())
        # 确保关闭Word应用
        try:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()
        except Exception as close_error:
            logger.error(f"关闭Word应用时出错: {close_error}")
        return False, None

# 自定义日期选择器
class DatePicker:
    def __init__(self, parent, initial_date=None):
        if initial_date is None:
            initial_date = date.today()
        
        self.date_var = tk.StringVar(value=initial_date.strftime('%Y-%m-%d'))
        
        self.year = tk.IntVar(value=initial_date.year)
        self.month = tk.IntVar(value=initial_date.month)
        self.day = tk.IntVar(value=initial_date.day)
        
        self.frame = tk.Frame(parent, bg="#f0f0f0")
        
        # 年份选择
        year_label = tk.Label(self.frame, text="年:", font=('Arial', 10), bg="#f0f0f0")
        year_label.pack(side=tk.LEFT, padx=(0, 2))
        
        years = list(range(date.today().year - 10, date.today().year + 2))
        year_combo = ttk.Combobox(self.frame, textvariable=self.year, values=years, width=6, font=('Arial', 10))
        year_combo.pack(side=tk.LEFT, padx=2)
        year_combo.bind('<<ComboboxSelected>>', self._update_date)
        year_combo.bind('<KeyRelease>', self._update_date)
        
        # 月份选择
        month_label = tk.Label(self.frame, text="月:", font=('Arial', 10), bg="#f0f0f0")
        month_label.pack(side=tk.LEFT, padx=(5, 2))
        
        months = list(range(1, 13))
        month_combo = ttk.Combobox(self.frame, textvariable=self.month, values=months, width=4, font=('Arial', 10))
        month_combo.pack(side=tk.LEFT, padx=2)
        month_combo.bind('<<ComboboxSelected>>', self._update_date)
        month_combo.bind('<KeyRelease>', self._update_date)
        
        # 日期选择
        day_label = tk.Label(self.frame, text="日:", font=('Arial', 10), bg="#f0f0f0")
        day_label.pack(side=tk.LEFT, padx=(5, 2))
        
        days = self._get_days_in_month(initial_date.year, initial_date.month)
        self.day_combo = ttk.Combobox(self.frame, textvariable=self.day, values=days, width=4, font=('Arial', 10))
        self.day_combo.pack(side=tk.LEFT, padx=2)
        self.day_combo.bind('<<ComboboxSelected>>', self._update_date)
        self.day_combo.bind('<KeyRelease>', self._update_date)
        
        # 当年月变化时更新日期选项
        self.year.trace('w', self._on_year_month_change)
        self.month.trace('w', self._on_year_month_change)
    
    def _get_days_in_month(self, year, month):
        days_in_month = calendar.monthrange(year, month)[1]
        return list(range(1, days_in_month + 1))
    
    def _on_year_month_change(self, *args):
        try:
            year = self.year.get()
            month = self.month.get()
            
            days = self._get_days_in_month(year, month)
            self.day_combo['values'] = days
            
            # 如果当前日期超出范围，调整为最大日期
            if self.day.get() > days[-1]:
                self.day.set(days[-1])
            
            self._update_date()
        except:
            pass
    
    def _update_date(self, *args):
        try:
            y = self.year.get()
            m = self.month.get()
            d = self.day.get()
            dt = date(y, m, d)
            self.date_var.set(dt.strftime('%Y-%m-%d'))
        except:
            pass
    
    def get_date(self):
        return self.date_var.get()
    
    def pack(self, **kwargs):
        self.frame.pack(**kwargs)
    
    def grid(self, **kwargs):
        self.frame.grid(**kwargs)

# 从文件名中提取序列号前缀
def extract_serial_prefix(filename):
    """
    提取文件名开头的序列号前缀
    例如: "SQI=JL-JL=YS-A06=3+表面粗糙度仪原始记录+ 20220415.doc"
    返回: "SQI=JL-JL=YS-A06=3"
    """
    name_without_ext = os.path.splitext(os.path.basename(filename))[0]
    
    # 提取到第一个"+"之前的部分，去除首尾空白
    plus_pos = name_without_ext.find('+')
    if plus_pos > 0:
        return name_without_ext[:plus_pos].strip()
    
    # 如果没有"+"，提取到第一个日期之前的部分
    date_match = re.match(r'^([^\d]*?)(?=\d{4}[-./年]\d{1,2})', name_without_ext)
    if date_match:
        return date_match.group(1).strip('+- ')
    
    return name_without_ext.strip()

# 从文件名中提取日期前的基础部分
def extract_base_filename(filename):
    """
    提取文件名中日期前的基础部分
    例如: "SQI=JL-JL=YS-A43+数显测高仪原始记录+ 2019年10月31日-数显测高仪-4.doc"
    返回: "SQI=JL-JL=YS-A43+数显测高仪原始记录+"
    """
    name_without_ext = os.path.splitext(os.path.basename(filename))[0]
    
    # 查找日期位置
    date_patterns = [
        r'\d{4}[-./年]\d{1,2}[-./月]\d{1,2}',  # YYYY-MM-DD or YYYY年MM月DD日
        r'\d{8}',  # YYYYMMDD
        r'\d{4}[-./]\d{2}[-./]\d{2}',  # YYYY-MM-DD with fixed width
    ]
    
    min_date_pos = len(name_without_ext)
    for pattern in date_patterns:
        match = re.search(pattern, name_without_ext)
        if match and match.start() < min_date_pos:
            min_date_pos = match.start()
    
    # 返回日期前的部分
    base_part = name_without_ext[:min_date_pos].rstrip(' +-')
    return base_part

# 提取文件名中的日期
def extract_date_from_filename(filename):
    """
    从文件名中提取日期，支持多种格式
    """
    patterns = [
        r'(\d{4}[-./]\d{1,2}[-./]\d{1,2})',  # YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD
        r'(\d{4}\d{2}\d{2})',  # YYYYMMDD
        r'(\d{4}[-./]\d{2}[-./]\d{2})',  # YYYY-MM-DD with fixed width
    ]
    
    for pattern in patterns:
        match = re.search(pattern, filename)
        if match:
            date_str = match.group(1)
            return date_str
    return None

# 格式化日期为标准格式 YYYY-MM-DD
def normalize_date(date_str):
    """
    将各种格式的日期标准化为 YYYY-MM-DD
    """
    if not date_str:
        return None
    
    date_str = date_str.replace('/', '-').replace('.', '-')
    
    try:
        date_formats = [
            '%Y-%m-%d',
            '%Y%m%d',
            '%Y-%m',
            '%Y%m',
        ]
        for fmt in date_formats:
            try:
                dt = datetime.strptime(date_str, fmt)
                return dt.strftime('%Y-%m-%d')
            except ValueError:
                continue
    except Exception:
        pass
    
    return date_str

# 计算文件名匹配度（基于序列号前缀完全匹配）
def calculate_filename_similarity(name1, name2):
    """
    计算两个文件名的匹配度（基于序列号前缀）
    只有序列号前缀完全相同时才返回1.0（匹配）
    否则返回0.0（不匹配）
    """
    prefix1 = extract_serial_prefix(name1)
    prefix2 = extract_serial_prefix(name2)
    
    if not prefix1 or not prefix2:
        return 0.0
    
    if prefix1 == prefix2:
        return 1.0
    
    return 0.0

# 从旧Word文档中读取指定字段的数据
def read_word_table_data(word_app, old_file):
    """
    读取旧Word文档中指定字段的数据
    需要读取的字段：器具名称、客户名称、型号/规格、联络信息、出厂编号、制造单位、精度等级、地点
    """
    try:
        doc = word_app.Documents.Open(old_file)
        table_data = {}
        
        # 需要读取的字段列表
        target_fields = ['器具名称', '客户名称', '型号/规格', '联络信息', '出厂编号', '制造单位', '精度等级', '地点']
        
        for i in range(1, doc.Paragraphs.Count + 1):
            para = doc.Paragraphs(i)
            para_text = para.Range.Text.strip()
            
            # 检查是否是目标字段（格式如 "器具名称: X射线荧光镀层测厚仪"）
            for target_field in target_fields:
                if target_field in para_text:
                    # 尝试从同一段落中提取值（"字段名: 值"格式）
                    # 查找冒号后的内容
                    colon_pos = para_text.find(':')
                    if colon_pos != -1 and colon_pos < len(para_text) - 1:
                        value = para_text[colon_pos + 1:].strip()
                        if value:
                            # 清理控制字符
                            value_clean = "".join(c for c in value if ord(c) >= 32)
                            if value_clean:
                                table_data[target_field] = value_clean
                                logger.info(f"读取到字段: {target_field} = {value_clean}")
                                break
                    
                    # 如果同一段落中没有值，尝试在下一个段落中读取
                    if target_field not in table_data and i < doc.Paragraphs.Count:
                        next_para = doc.Paragraphs(i + 1)
                        next_text = next_para.Range.Text.strip()
                        if next_text and next_text != target_field:
                            # 清理控制字符
                            next_text_clean = "".join(c for c in next_text if ord(c) >= 32)
                            if next_text_clean:
                                table_data[target_field] = next_text_clean
                                logger.info(f"读取到字段(下一段落): {target_field} = {next_text_clean}")
                                break
        
        doc.Close(False)
        return table_data
    except Exception as e:
        logger.error(f"读取Word文档数据时出错: {e}")
        return {}

# 将数据写入Word文档
def write_word_table_data(word_app, target_file, table_data, output_file):
    """
    将数据写入Word文档并保存
    """
    doc = None
    try:
        doc = word_app.Documents.Open(target_file)
        word_app.Selection.Collapse(Direction=1)
        
        for field_name, value in table_data.items():
            found = False
            for i in range(1, doc.Paragraphs.Count + 1):
                para = doc.Paragraphs(i)
                para_text = para.Range.Text.strip()
                
                if field_name in para_text or field_name.strip() in para_text:
                    # 在字段名的下一个段落中插入值
                    if i < doc.Paragraphs.Count:
                        next_para = doc.Paragraphs(i + 1)
                        
                        # 使用更安全的方式写入：先删除原文本，再插入新文本
                        try:
                            # 选中段落文本（不含段落标记）
                            next_para_range = next_para.Range.Duplicate
                            if next_para_range.End > next_para_range.Start + 1:
                                next_para_range.End = next_para_range.End - 1
                            next_para_range.Delete()
                            next_para_range.InsertAfter(str(value))
                            logger.info(f"写入字段: {field_name} = {value}")
                        except Exception as e:
                            logger.error(f"写入字段失败 {field_name}: {e}")
                    
                    found = True
                    break
            
            if not found:
                logger.warning(f"未找到字段: {field_name}")
        
        # 根据输出文件扩展名选择保存格式
        output_ext = os.path.splitext(output_file)[1].lower()
        if output_ext == '.docx':
            file_format = 16  # wdFormatXMLDocument
        elif output_ext == '.doc':
            file_format = 0  # wdFormatDocument
        else:
            file_format = 16
        
        doc.SaveAs(output_file, FileFormat=file_format)
        doc.Close(False)
        doc = None
        return True
    except Exception as e:
        logger.error(f"写入Word文档数据时出错: {e}")
        try:
            if doc:
                doc.Close(False)
        except:
            pass
        return False

# 历年证书改最新功能
def update_certificates_to_latest(selected_date, history_folder, template_folder):
    """
    遍历历年证书文件夹，修改Excel日期和更新Word文档
    """
    word = None
    try:
        history_folder = os.path.abspath(history_folder)
        template_folder = os.path.abspath(template_folder)
        
        logger.info(f"开始处理历年证书改最新")
        logger.info(f"历史证书文件夹: {history_folder}")
        logger.info(f"最新模板文件夹: {template_folder}")
        logger.info(f"选择日期: {selected_date}")
        
        word_app = detect_office_app()
        if not word_app:
            logger.error("未找到Office或WPS Word应用")
            return False, []
        
        word = win32com.client.Dispatch(word_app)
        word.Visible = False
        logger.info("Word应用启动成功")
        
        output_files = []
        processed_dirs = set()
        serial_num = 0  # 序号计数器
        
        for root, dirs, files in os.walk(history_folder):
            for file in files:
                file_path = os.path.join(root, file)
                
                if '计量证书导入格式' in file and (file.endswith('.xls') or file.endswith('.xlsx')):
                    logger.info(f"处理Excel文件: {file}")
                    try:
                        df = pd.read_excel(file_path)
                        df.columns = [col.strip() for col in df.columns]
                        
                        if '检测日期' in df.columns:
                            df['检测日期'] = selected_date
                            output_excel_path = os.path.join(history_folder, file)
                            df.to_excel(output_excel_path, index=False)
                            output_files.append(output_excel_path)
                            logger.info(f"Excel文件检测日期已更新为: {selected_date}")
                        else:
                            logger.warning(f"Excel文件中未找到'检测日期'列: {file}")
                    except Exception as e:
                        logger.error(f"处理Excel文件失败: {e}")
                
                elif '原始记录' in file and (file.endswith('.doc') or file.endswith('.docx')):
                    logger.info(f"处理Word文件: {file}")
                    
                    template_match = find_best_template_match(file, template_folder)
                    if not template_match:
                        logger.warning(f"未找到匹配的模板文件: {file}")
                        continue
                    
                    old_date = extract_date_from_filename(file)
                    new_date = extract_date_from_filename(os.path.basename(template_match))
                    
                    old_date_normalized = normalize_date(old_date) if old_date else None
                    new_date_normalized = normalize_date(new_date) if new_date else None
                    
                    logger.info(f"旧文件日期: {old_date_normalized}, 模板文件日期: {new_date_normalized}")
                    
                    # 如果日期一致，跳过
                    if old_date_normalized and new_date_normalized and old_date_normalized == new_date_normalized:
                        logger.info(f"日期一致，跳过: {file}")
                        continue
                    
                    # 读取旧文件中的字段数据
                    logger.info(f"开始读取旧文件数据: {file}")
                    table_data = read_word_table_data(word, file_path)
                    if not table_data:
                        logger.warning(f"未读取到数据: {file}")
                        continue
                    
                    # 复制最新模板到历年证书目录
                    import shutil
                    
                    # 生成输出文件名：序号_器具名称_最新模板文件名（保持与模板相同的扩展名）
                    serial_num += 1
                    template_ext = os.path.splitext(template_match)[1]
                    template_base_name = os.path.splitext(os.path.basename(template_match))[0]
                    
                    # 获取器具名称
                    device_name = table_data.get('器具名称', '未知器具')
                    
                    # 清理文件名中的非法字符：去除控制字符和Windows保留字符
                    # 先去除所有控制字符（ASCII 0-31）
                    device_name_clean = "".join(c for c in device_name if ord(c) >= 32 and c not in r'<>:"/\|?*')
                    # 去除首尾空白
                    device_name_clean = device_name_clean.strip()
                    
                    # 如果清理后为空，使用默认值
                    if not device_name_clean:
                        device_name_clean = '未知器具'
                    
                    output_filename = f"{serial_num}_{device_name_clean}_{template_base_name}{template_ext}"
                    output_path = os.path.join(history_folder, output_filename)
                    
                    logger.info(f"复制模板: {template_match} -> {output_path}")
                    shutil.copy2(template_match, output_path)
                    
                    # 填充数据到复制的模板中
                    if write_word_table_data(word, output_path, table_data, output_path):
                        output_files.append(output_path)
                        logger.info(f"Word文件已更新: {output_filename}")
        
        word.Quit()
        word = None
        logger.info("Word应用关闭成功")
        
        return True, output_files
        
    except Exception as e:
        logger.error(f"处理历年证书改最新时出错: {e}")
        import traceback
        logger.error(traceback.format_exc())
        try:
            if word:
                word.Quit()
        except:
            pass
        return False, []

# 查找最佳匹配的模板文件
def find_best_template_match(old_filename, template_folder):
    """
    在模板文件夹中查找与旧文件名重合度最高的文件
    """
    template_files = []
    for root, dirs, files in os.walk(template_folder):
        for file in files:
            if '原始记录' in file and (file.endswith('.doc') or file.endswith('.docx')):
                template_files.append(os.path.join(root, file))
    
    if not template_files:
        return None
    
    if len(template_files) == 1:
        return template_files[0]
    
    best_match = None
    best_score = 0
    
    for template_file in template_files:
        score = calculate_filename_similarity(old_filename, template_file)
        logger.info(f"文件 {os.path.basename(template_file)} 与 {old_filename} 的相似度: {score}")
        
        if score > best_score:
            best_score = score
            best_match = template_file
    
    return best_match

# 带进度条的Excel导出Word函数
def fill_word_document_with_progress(word_file, data, field_mapping, output_dir, progress_bar, progress_label, root):
    word = None
    doc = None
    try:
        word_file = os.path.abspath(word_file)
        output_dir = os.path.abspath(output_dir)
        
        word_app = detect_office_app()
        if not word_app:
            logger.error("未找到Office或WPS Word应用")
            return False
        
        word = win32com.client.Dispatch(word_app)
        word.Visible = False
        
        total = len(data)
        logger.info(f"共需处理{total}条记录")
        
        for index, row in data.iterrows():
            try:
                progress = int((index / total) * 100)
                progress_bar['value'] = progress
                progress_label.config(text=f"处理进度: {index+1}/{total} ({progress}%)")
                root.update()
                
                doc = word.Documents.Open(word_file)
                
                for excel_field, word_field in field_mapping.items():
                    matched_field = None
                    for col in row.index:
                        if col.strip() == excel_field.strip():
                            matched_field = col
                            break
                    
                    if matched_field:
                        value = row[matched_field]
                        if excel_field.strip() == '检验地点':
                            value = process_location(value)
                        if excel_field.strip() == '检测日期' and pd.notna(value):
                            if isinstance(value, pd.Timestamp):
                                year = value.strftime('%Y')
                                month = value.strftime('%m')
                                day = value.strftime('%d')
                                value = f"{year}年{month}月{day}日"
                        
                        replace_text = str(value) if pd.notna(value) else ''
                        
                        found = False
                        for i in range(1, doc.Paragraphs.Count + 1):
                            para = doc.Paragraphs(i)
                            para_text = para.Range.Text.strip()
                            if word_field in para_text or word_field.strip() in para_text:
                                if i < doc.Paragraphs.Count:
                                    next_para = doc.Paragraphs(i + 1)
                                    next_para.Range.Text = replace_text
                                    if excel_field.strip() == '检测日期':
                                        next_para.Format.Alignment = 2
                                found = True
                                break
                        
                        if not found:
                            for i in range(1, doc.Paragraphs.Count + 1):
                                para = doc.Paragraphs(i)
                                para_text = para.Range.Text.strip()
                                if any(keyword in para_text for keyword in [word_field, word_field.strip()]):
                                    if i < doc.Paragraphs.Count:
                                        next_para = doc.Paragraphs(i + 1)
                                        next_para.Range.Text = replace_text
                                        if excel_field.strip() == '检测日期':
                                            next_para.Format.Alignment = 2
                                    found = True
                                    break
                
                serial_num = str(index + 1).zfill(2)
                sample_name = None
                for col in row.index:
                    if col.strip() == '样品名称':
                        sample_name = str(row[col]).strip()
                        break
                if not sample_name or pd.isna(sample_name):
                    sample_name = "未知样品"
                sample_name_clean = "".join(c for c in sample_name if c not in r'<>:"/\|?*')
                source_file_name = os.path.splitext(os.path.basename(word_file))[0]
                output_file = os.path.join(output_dir, f"{serial_num}_{sample_name_clean}_{source_file_name}.docx")
                output_file = os.path.abspath(output_file)
                doc.SaveAs(output_file, FileFormat=16)
                doc.Close()
                doc = None
            except Exception as e:
                logger.error(f"处理记录时出错: {e}")
                if doc:
                    try:
                        doc.Close(False)
                        doc = None
                    except:
                        pass
                continue
        
        progress_bar['value'] = 100
        progress_label.config(text=f"处理完成: {total}/{total} (100%)")
        root.update()
        
        word.Quit()
        return True
    except Exception as e:
        logger.error(f"填写Word文档时出错: {e}")
        try:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()
        except:
            pass
        return False

# 带进度条的文件夹模式函数
def fill_word_document_from_folder_with_progress(folder_path, data, field_mapping, output_dir, copy_qis, progress_bar, progress_label, root):
    word = None
    doc = None
    copied_dirs = set()
    try:
        folder_path = os.path.abspath(folder_path)
        output_dir = os.path.abspath(output_dir)
        
        word_app = detect_office_app()
        if not word_app:
            logger.error("未找到Office或WPS Word应用")
            return False
        
        word = win32com.client.Dispatch(word_app)
        word.Visible = False
        
        total = len(data)
        logger.info(f"共需处理{total}条记录")
        
        for index, row in data.iterrows():
            try:
                progress = int((index / total) * 100)
                progress_bar['value'] = progress
                progress_label.config(text=f"处理进度: {index+1}/{total} ({progress}%)")
                root.update()
                
                sample_name = None
                for col in row.index:
                    if col.strip() == '样品名称':
                        sample_name = str(row[col]).strip()
                        break
                if not sample_name or pd.isna(sample_name):
                    continue
                
                matched_word_file = find_matching_word_file(folder_path, sample_name)
                if not matched_word_file:
                    continue
                
                doc = word.Documents.Open(matched_word_file)
                
                for excel_field, word_field in field_mapping.items():
                    matched_field = None
                    for col in row.index:
                        if col.strip() == excel_field.strip():
                            matched_field = col
                            break
                    
                    if matched_field:
                        value = row[matched_field]
                        if excel_field.strip() == '检验地点':
                            value = process_location(value)
                        if excel_field.strip() == '检测日期' and pd.notna(value):
                            if isinstance(value, pd.Timestamp):
                                year = value.strftime('%Y')
                                month = value.strftime('%m')
                                day = value.strftime('%d')
                                value = f"{year}年{month}月{day}日"
                        
                        replace_text = str(value) if pd.notna(value) else ''
                        
                        found = False
                        for i in range(1, doc.Paragraphs.Count + 1):
                            para = doc.Paragraphs(i)
                            para_text = para.Range.Text.strip()
                            if word_field in para_text or word_field.strip() in para_text:
                                if i < doc.Paragraphs.Count:
                                    next_para = doc.Paragraphs(i + 1)
                                    next_para.Range.Text = replace_text
                                    if excel_field.strip() == '检测日期':
                                        next_para.Format.Alignment = 2
                                found = True
                                break
                        
                        if not found:
                            for i in range(1, doc.Paragraphs.Count + 1):
                                para = doc.Paragraphs(i)
                                para_text = para.Range.Text.strip()
                                if any(keyword in para_text for keyword in [word_field, word_field.strip()]):
                                    if i < doc.Paragraphs.Count:
                                        next_para = doc.Paragraphs(i + 1)
                                        next_para.Range.Text = replace_text
                                        if excel_field.strip() == '检测日期':
                                            next_para.Format.Alignment = 2
                                    found = True
                                    break
                
                serial_num = str(index + 1).zfill(2)
                s_name = sample_name if sample_name else "未知样品"
                sample_name_clean = "".join(c for c in s_name if c not in r'<>:"/\|?*')
                source_file_name = os.path.splitext(os.path.basename(matched_word_file))[0]
                output_file = os.path.join(output_dir, f"{serial_num}_{sample_name_clean}_{source_file_name}.docx")
                output_file = os.path.abspath(output_file)
                doc.SaveAs(output_file, FileFormat=16)
                doc.Close()
                doc = None
                
                if copy_qis:
                    matched_dir = os.path.dirname(matched_word_file)
                    copy_qis_inner_pages(matched_dir, output_dir, copied_dirs)
            except Exception as e:
                logger.error(f"处理记录时出错: {e}")
                if doc:
                    try:
                        doc.Close(False)
                        doc = None
                    except:
                        pass
                continue
        
        progress_bar['value'] = 100
        progress_label.config(text=f"处理完成: {total}/{total} (100%)")
        root.update()
        
        word.Quit()
        return True
    except Exception as e:
        logger.error(f"填写Word文档时出错: {e}")
        try:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()
        except:
            pass
        return False

# 带进度条的历年证书改最新函数
def update_certificates_to_latest_with_progress(selected_date, history_folder, template_folder, progress_bar, progress_label, root):
    word = None
    try:
        history_folder = os.path.abspath(history_folder)
        template_folder = os.path.abspath(template_folder)
        
        word_app = detect_office_app()
        if not word_app:
            logger.error("未找到Office或WPS Word应用")
            return False
        
        word = win32com.client.Dispatch(word_app)
        word.Visible = False
        
        # 先统计总文件数
        total_files = 0
        file_list = []
        for root_dir, dirs, files in os.walk(history_folder):
            for file in files:
                if ('计量证书导入格式' in file and (file.endswith('.xls') or file.endswith('.xlsx'))) or \
                   ('原始记录' in file and (file.endswith('.doc') or file.endswith('.docx'))):
                    total_files += 1
                    file_list.append((root_dir, file))
        
        logger.info(f"共找到{total_files}个文件需要处理")
        
        for idx, (root_dir, file) in enumerate(file_list):
            progress = int((idx / total_files) * 100) if total_files > 0 else 0
            progress_bar['value'] = progress
            progress_label.config(text=f"处理进度: {idx+1}/{total_files} ({progress}%) - {file}")
            root.update()
            
            file_path = os.path.join(root_dir, file)
            
            if '计量证书导入格式' in file and (file.endswith('.xls') or file.endswith('.xlsx')):
                try:
                    df = pd.read_excel(file_path)
                    df.columns = [col.strip() for col in df.columns]
                    if '检测日期' in df.columns:
                        df['检测日期'] = selected_date
                        df.to_excel(file_path, index=False)
                        logger.info(f"Excel文件检测日期已更新为: {selected_date}")
                except Exception as e:
                    logger.error(f"处理Excel文件失败: {e}")
            
            elif '原始记录' in file and (file.endswith('.doc') or file.endswith('.docx')):
                try:
                    template_match = find_best_template_match(file, template_folder)
                    if not template_match:
                        continue
                    
                    old_date = extract_date_from_filename(file)
                    new_date = extract_date_from_filename(os.path.basename(template_match))
                    old_date_normalized = normalize_date(old_date) if old_date else None
                    new_date_normalized = normalize_date(new_date) if new_date else None
                    
                    if old_date_normalized and new_date_normalized and old_date_normalized == new_date_normalized:
                        continue
                    
                    table_data = read_word_table_data(word, file_path)
                    if not table_data:
                        continue
                    
                    serial_num = idx + 1
                    device_name = table_data.get('器具名称', '未知器具')
                    device_name_clean = "".join(c for c in device_name if ord(c) >= 32 and c not in r'<>:"/\|?*').strip()
                    if not device_name_clean:
                        device_name_clean = '未知器具'
                    
                    template_ext = os.path.splitext(template_match)[1]
                    template_base_name = os.path.splitext(os.path.basename(template_match))[0]
                    output_filename = f"{serial_num}_{device_name_clean}_{template_base_name}{template_ext}"
                    output_path = os.path.join(history_folder, output_filename)
                    
                    import shutil
                    shutil.copy2(template_match, output_path)
                    write_word_table_data(word, output_path, table_data, output_path)
                except Exception as e:
                    logger.error(f"处理Word文件失败: {e}")
        
        progress_bar['value'] = 100
        progress_label.config(text=f"处理完成: {total_files}/{total_files} (100%)")
        root.update()
        
        word.Quit()
        return True
    except Exception as e:
        logger.error(f"处理历年证书改最新时出错: {e}")
        try:
            if word:
                word.Quit()
        except:
            pass
        return False

# 创建Excel导出Word原始记录tab页
def create_excel_to_word_tab(parent):
    frame = tk.Frame(parent, bg="#f0f0f0", padx=30, pady=30)
    frame.pack(fill=tk.BOTH, expand=True)
    
    frame.columnconfigure(0, weight=1)
    frame.columnconfigure(1, weight=3)
    frame.columnconfigure(2, weight=1)
    
    root = parent.winfo_toplevel()
    
    excel_path = tk.StringVar()
    word_path = tk.StringVar()
    folder_path = tk.StringVar()
    use_folder = tk.BooleanVar(value=False)
    copy_qis = tk.BooleanVar(value=False)
    start_row = tk.StringVar(value="1")
    end_row = tk.StringVar(value="")
    
    def select_excel():
        filetypes = [("Excel files", "*.xls;*.xlsx"), ("All files", "*.*")]
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            path = os.path.abspath(path)
            excel_path.set(path)
    
    def select_word():
        filetypes = [("Word files", "*.doc;*.docx"), ("All files", "*.*")]
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            path = os.path.abspath(path)
            word_path.set(path)
    
    def select_folder():
        path = filedialog.askdirectory()
        if path:
            path = os.path.abspath(path)
            folder_path.set(path)
    
    def toggle_word_source():
        if use_folder.get():
            word_label.config(text="Word文件夹:")
            word_entry.config(textvariable=folder_path)
            word_button.config(command=select_folder)
            folder_path.set("")
        else:
            word_label.config(text="Word文件:")
            word_entry.config(textvariable=word_path)
            word_button.config(command=select_word)
            word_path.set("")
    
    def run_import():
        def import_task():
            try:
                excel = excel_path.get()
                word = word_path.get()
                folder = folder_path.get()
                
                if not excel:
                    logger.error("未选择Excel文件")
                    messagebox.showerror("错误", "请选择Excel文件")
                    progress_bar['value'] = 0
                    progress_label.config(text="")
                    root.update()
                    return
                
                if use_folder.get():
                    if not folder:
                        logger.error("未选择Word文件夹")
                        messagebox.showerror("错误", "请选择Word文件夹")
                        progress_bar['value'] = 0
                        progress_label.config(text="")
                        root.update()
                        return
                    if not os.path.exists(folder):
                        logger.error(f"Word文件夹不存在: {folder}")
                        messagebox.showerror("错误", f"Word文件夹不存在: {folder}")
                        progress_bar['value'] = 0
                        progress_label.config(text="")
                        root.update()
                        return
                else:
                    if not word:
                        logger.error("未选择Word文件")
                        messagebox.showerror("错误", "请选择Word文件")
                        progress_bar['value'] = 0
                        progress_label.config(text="")
                        root.update()
                        return
                    if not os.path.exists(word):
                        logger.error(f"Word文件不存在: {word}")
                        messagebox.showerror("错误", f"Word文件不存在: {word}")
                        progress_bar['value'] = 0
                        progress_label.config(text="")
                        root.update()
                        return
                
                if not os.path.exists(excel):
                    logger.error(f"Excel文件不存在: {excel}")
                    messagebox.showerror("错误", f"Excel文件不存在: {excel}")
                    progress_bar['value'] = 0
                    progress_label.config(text="")
                    root.update()
                    return
                
                logger.info("获取字段映射")
                field_mapping = get_field_mapping()
                logger.info(f"字段映射: {field_mapping}")
                
                logger.info("开始读取Excel数据")
                data = read_excel_data(excel)
                if data is None:
                    logger.error("无法读取Excel数据")
                    messagebox.showerror("错误", "无法读取Excel数据，请查看日志文件了解详情")
                    progress_bar['value'] = 0
                    progress_label.config(text="")
                    root.update()
                    return
                logger.info(f"成功读取Excel数据，共{len(data)}条记录")
                
                try:
                    start = int(start_row.get()) - 1
                    if start < 0:
                        start = 0
                except ValueError:
                    start = 0
                
                total_rows = len(data)
                try:
                    end_str = end_row.get().strip()
                    if end_str:
                        end = int(end_str)
                        if end > total_rows:
                            end = total_rows
                    else:
                        end = total_rows
                except ValueError:
                    end = total_rows
                
                if start >= end:
                    logger.error("开始行不能大于或等于结束行")
                    messagebox.showerror("错误", "开始行不能大于或等于结束行")
                    progress_bar['value'] = 0
                    progress_label.config(text="")
                    root.update()
                    return
                
                data = data.iloc[start:end]
                actual_total = len(data)
                logger.info(f"筛选后数据范围: {start+1} 到 {end}，共{actual_total}条记录")
                
                output_dir = os.path.dirname(os.path.abspath(excel))
                logger.info(f"输出目录: {output_dir}")
                
                # 根据记录数计算工作量
                if actual_total <= 0:
                    logger.info("没有需要处理的数据")
                    messagebox.showinfo("提示", "没有需要处理的数据")
                    progress_bar['value'] = 0
                    progress_label.config(text="")
                    root.update()
                    return
                
                # 禁用按钮防止重复点击
                import_button.config(state=tk.DISABLED)
                progress_bar['value'] = 0
                
                if use_folder.get():
                    logger.info("使用文件夹模式，为每条记录查找匹配的Word文件")
                    processed = 0
                    
                    # 需要重写处理逻辑来更新进度条
                    success = fill_word_document_from_folder_with_progress(
                        folder, data, field_mapping, output_dir, copy_qis.get(),
                        progress_bar, progress_label, root
                    )
                else:
                    logger.info("开始填写Word文档")
                    success = fill_word_document_with_progress(
                        word, data, field_mapping, output_dir,
                        progress_bar, progress_label, root
                    )
                
                if success:
                    logger.info(f"数据导入成功！")
                    messagebox.showinfo("成功", f"数据导入成功！")
                else:
                    logger.error("数据导入失败！")
                    messagebox.showerror("错误", "数据导入失败，请查看日志文件了解详情")
                
                progress_bar['value'] = 0
                progress_label.config(text="")
                import_button.config(state=tk.NORMAL)
                root.update()
                
            except Exception as e:
                logger.error(f"导入任务异常: {e}")
                import traceback
                logger.error(traceback.format_exc())
                messagebox.showerror("错误", f"导入任务异常: {e}")
                progress_bar['value'] = 0
                progress_label.config(text="")
                import_button.config(state=tk.NORMAL)
                root.update()
        
        # 在新线程中运行导入任务
        threading.Thread(target=import_task, daemon=True).start()
    
    title_label = tk.Label(frame, text="Excel导出Word原始记录", font=('Arial', 14, 'bold'), bg="#f0f0f0", fg="#333333")
    title_label.grid(row=0, column=0, columnspan=3, pady=20, sticky=tk.NSEW)
    
    excel_label = tk.Label(frame, text="Excel文件:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=8, anchor='e')
    excel_label.grid(row=1, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    excel_entry = tk.Entry(frame, textvariable=excel_path, width=50, font=('Arial', 10), bd=2, relief=tk.GROOVE)
    excel_entry.grid(row=1, column=1, pady=10, sticky=tk.W)
    excel_button = tk.Button(frame, text="浏览", command=select_excel, font=('Arial', 10), bg="#4CAF50", fg="white", bd=1, relief=tk.RAISED, padx=10, pady=2)
    excel_button.grid(row=1, column=2, padx=10, pady=10, sticky=tk.W)
    
    word_source_label = tk.Label(frame, text="Word来源:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=8, anchor='e')
    word_source_label.grid(row=2, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    
    word_source_frame = tk.Frame(frame, bg="#f0f0f0")
    word_source_frame.grid(row=2, column=1, columnspan=2, sticky=tk.W, pady=10)
    
    tk.Radiobutton(word_source_frame, text="Word文件", variable=use_folder, value=False, command=toggle_word_source, font=('Arial', 10), bg="#f0f0f0").pack(side=tk.LEFT, padx=5)
    tk.Radiobutton(word_source_frame, text="Word文件夹", variable=use_folder, value=True, command=toggle_word_source, font=('Arial', 10), bg="#f0f0f0").pack(side=tk.LEFT, padx=5)
    
    word_label = tk.Label(frame, text="Word文件:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=8, anchor='e')
    word_label.grid(row=3, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    word_entry = tk.Entry(frame, textvariable=word_path, width=50, font=('Arial', 10), bd=2, relief=tk.GROOVE)
    word_entry.grid(row=3, column=1, pady=10, sticky=tk.W)
    word_button = tk.Button(frame, text="浏览", command=select_word, font=('Arial', 10), bg="#2196F3", fg="white", bd=1, relief=tk.RAISED, padx=10, pady=2)
    word_button.grid(row=3, column=2, padx=10, pady=10, sticky=tk.W)
    
    copy_qis_label = tk.Label(frame, text="附加选项:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=8, anchor='e')
    copy_qis_label.grid(row=4, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    
    copy_qis_checkbox = tk.Checkbutton(frame, text="复制QIS内页", variable=copy_qis, font=('Arial', 10), bg="#f0f0f0")
    copy_qis_checkbox.grid(row=4, column=1, sticky=tk.W, pady=10, padx=(0, 10))
    
    row_range_label = tk.Label(frame, text="行范围:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=8, anchor='e')
    row_range_label.grid(row=5, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    
    row_range_frame = tk.Frame(frame, bg="#f0f0f0")
    row_range_frame.grid(row=5, column=1, columnspan=2, sticky=tk.W, pady=10)
    
    start_label = tk.Label(row_range_frame, text="开始行:", font=('Arial', 10), bg="#f0f0f0")
    start_label.pack(side=tk.LEFT, padx=(0, 2))
    
    start_spinbox = tk.Spinbox(row_range_frame, from_=1, to=9999, textvariable=start_row, width=5, font=('Arial', 10))
    start_spinbox.pack(side=tk.LEFT, padx=2)
    
    end_label = tk.Label(row_range_frame, text="结束行:", font=('Arial', 10), bg="#f0f0f0")
    end_label.pack(side=tk.LEFT, padx=(10, 2))
    
    end_entry = tk.Entry(row_range_frame, textvariable=end_row, width=5, font=('Arial', 10))
    end_entry.pack(side=tk.LEFT, padx=2)
    
    empty_label = tk.Label(row_range_frame, text="(留空=全部)", font=('Arial', 9), bg="#f0f0f0", fg="#999999")
    empty_label.pack(side=tk.LEFT, padx=(5, 0))
    
    # 进度条
    progress_frame = tk.Frame(frame, bg="#f0f0f0")
    progress_frame.grid(row=6, column=0, columnspan=3, pady=10, padx=(0, 10), sticky=tk.EW)
    
    progress_label = tk.Label(progress_frame, text="", font=('Arial', 10), bg="#f0f0f0", fg="#333333")
    progress_label.pack(fill=tk.X, pady=(0, 2))
    
    progress_bar = ttk.Progressbar(progress_frame, orient=tk.HORIZONTAL, length=600, mode='determinate')
    progress_bar.pack(fill=tk.X)
    
    # 执行按钮
    import_button = tk.Button(frame, text="开始导入", command=run_import, font=('Arial', 12, 'bold'), bg="#FF9800", fg="white", bd=1, relief=tk.RAISED, padx=20, pady=5)
    import_button.grid(row=7, column=0, columnspan=3, pady=10, sticky=tk.NSEW)
    
    # 底部信息
    info_label = tk.Label(frame, text="支持格式: .xls, .xlsx, .doc, .docx", font=('Arial', 9), bg="#f0f0f0", fg="#666666")
    info_label.grid(row=8, column=0, columnspan=3, sticky=tk.NSEW)

# 创建历年证书改最新tab页
def create_update_certificates_tab(parent):
    frame = tk.Frame(parent, bg="#f0f0f0", padx=30, pady=30)
    frame.pack(fill=tk.BOTH, expand=True)
    
    frame.columnconfigure(0, weight=1)
    frame.columnconfigure(1, weight=3)
    frame.columnconfigure(2, weight=1)
    
    root = parent.winfo_toplevel()
    
    history_folder_path = tk.StringVar()
    template_folder_path = tk.StringVar()
    date_picker = DatePicker(frame, date.today())
    
    def select_history_folder():
        path = filedialog.askdirectory()
        if path:
            path = os.path.abspath(path)
            history_folder_path.set(path)
    
    def select_template_folder():
        path = filedialog.askdirectory()
        if path:
            path = os.path.abspath(path)
            template_folder_path.set(path)
    
    def run_update():
        history_folder = history_folder_path.get()
        template_folder = template_folder_path.get()
        selected_date = date_picker.get_date()
        
        def update_task():
            try:
                logger.info(f"开始执行历年证书改最新操作")
                logger.info(f"历史证书文件夹: {history_folder}")
                logger.info(f"最新模板文件夹: {template_folder}")
                logger.info(f"选择日期: {selected_date}")
                
                if not history_folder:
                    logger.error("未选择历年证书文件夹")
                    messagebox.showerror("错误", "请选择历年证书文件夹")
                    progress_bar2['value'] = 0
                    progress_label2.config(text="")
                    root.update()
                    return
                if not os.path.exists(history_folder):
                    logger.error(f"历年证书文件夹不存在: {history_folder}")
                    messagebox.showerror("错误", f"历年证书文件夹不存在: {history_folder}")
                    progress_bar2['value'] = 0
                    progress_label2.config(text="")
                    root.update()
                    return
                
                if not template_folder:
                    logger.error("未选择最新模板文件夹")
                    messagebox.showerror("错误", "请选择最新模板文件夹")
                    progress_bar2['value'] = 0
                    progress_label2.config(text="")
                    root.update()
                    return
                if not os.path.exists(template_folder):
                    logger.error(f"最新模板文件夹不存在: {template_folder}")
                    messagebox.showerror("错误", f"最新模板文件夹不存在: {template_folder}")
                    progress_bar2['value'] = 0
                    progress_label2.config(text="")
                    root.update()
                    return
                
                if not selected_date:
                    logger.error("未选择日期")
                    messagebox.showerror("错误", "请选择日期")
                    progress_bar2['value'] = 0
                    progress_label2.config(text="")
                    root.update()
                    return
                
                update_button.config(state=tk.DISABLED)
                progress_bar2['value'] = 0
                
                success = update_certificates_to_latest_with_progress(
                    selected_date, history_folder, template_folder,
                    progress_bar2, progress_label2, root
                )
                
                if success:
                    logger.info(f"历年证书改最新成功！")
                    messagebox.showinfo("成功", f"历年证书改最新成功！")
                else:
                    logger.error("历年证书改最新失败！")
                    messagebox.showerror("错误", "历年证书改最新失败，请查看日志文件了解详情")
                
                progress_bar2['value'] = 0
                progress_label2.config(text="")
                update_button.config(state=tk.NORMAL)
                root.update()
                
            except Exception as e:
                logger.error(f"更新任务异常: {e}")
                import traceback
                logger.error(traceback.format_exc())
                messagebox.showerror("错误", f"更新任务异常: {e}")
                progress_bar2['value'] = 0
                progress_label2.config(text="")
                update_button.config(state=tk.NORMAL)
                root.update()
        
        threading.Thread(target=update_task, daemon=True).start()
    
    title_label = tk.Label(frame, text="历年证书改最新", font=('Arial', 14, 'bold'), bg="#f0f0f0", fg="#333333")
    title_label.grid(row=0, column=0, columnspan=3, pady=20, sticky=tk.NSEW)
    
    date_label = tk.Label(frame, text="选择日期:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=10, anchor='e')
    date_label.grid(row=1, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    
    date_picker.grid(row=1, column=1, sticky=tk.W, pady=10, padx=(0, 10))
    
    history_label = tk.Label(frame, text="历年证书:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=10, anchor='e')
    history_label.grid(row=2, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    history_entry = tk.Entry(frame, textvariable=history_folder_path, width=50, font=('Arial', 10), bd=2, relief=tk.GROOVE)
    history_entry.grid(row=2, column=1, pady=10, sticky=tk.W)
    history_button = tk.Button(frame, text="浏览", command=select_history_folder, font=('Arial', 10), bg="#4CAF50", fg="white", bd=1, relief=tk.RAISED, padx=10, pady=2)
    history_button.grid(row=2, column=2, padx=10, pady=10, sticky=tk.W)
    
    template_label = tk.Label(frame, text="最新模板:", font=('Arial', 11), bg="#f0f0f0", fg="#333333", width=10, anchor='e')
    template_label.grid(row=3, column=0, sticky=tk.E, pady=10, padx=(0, 10))
    template_entry = tk.Entry(frame, textvariable=template_folder_path, width=50, font=('Arial', 10), bd=2, relief=tk.GROOVE)
    template_entry.grid(row=3, column=1, pady=10, sticky=tk.W)
    template_button = tk.Button(frame, text="浏览", command=select_template_folder, font=('Arial', 10), bg="#2196F3", fg="white", bd=1, relief=tk.RAISED, padx=10, pady=2)
    template_button.grid(row=3, column=2, padx=10, pady=10, sticky=tk.W)
    
    update_button = tk.Button(frame, text="开始更新", command=run_update, font=('Arial', 12, 'bold'), bg="#FF9800", fg="white", bd=1, relief=tk.RAISED, padx=20, pady=5)
    update_button.grid(row=4, column=0, columnspan=3, pady=10, sticky=tk.NSEW)
    
    # 进度条
    progress_frame2 = tk.Frame(frame, bg="#f0f0f0")
    progress_frame2.grid(row=5, column=0, columnspan=3, pady=10, padx=(0, 10), sticky=tk.EW)
    
    progress_label2 = tk.Label(progress_frame2, text="", font=('Arial', 10), bg="#f0f0f0", fg="#333333")
    progress_label2.pack(fill=tk.X, pady=(0, 2))
    
    progress_bar2 = ttk.Progressbar(progress_frame2, orient=tk.HORIZONTAL, length=600, mode='determinate')
    progress_bar2.pack(fill=tk.X)
    
    info_label = tk.Label(frame, text="功能: 1.修改Excel中检测日期 2.更新Word文档到最新模板", font=('Arial', 9), bg="#f0f0f0", fg="#666666")
    info_label.grid(row=6, column=0, columnspan=3, sticky=tk.NSEW)

# 创建GUI界面
def create_gui():
    root = tk.Tk()
    root.title("Excel to Word 工具")
    root.geometry("750x580")
    root.resizable(False, False)
    
    # 设置背景颜色
    root.configure(bg="#f0f0f0")
    
    # 创建Tab控件
    tab_control = ttk.Notebook(root)
    tab_control.pack(expand=True, fill='both')
    
    tab1 = tk.Frame(tab_control, bg="#f0f0f0")
    tab2 = tk.Frame(tab_control, bg="#f0f0f0")
    
    tab_control.add(tab1, text=' Excel导出Word原始记录 ')
    tab_control.add(tab2, text=' 历年证书改最新 ')
    
    create_excel_to_word_tab(tab1)
    create_update_certificates_tab(tab2)
    
    root.mainloop()

# 主函数
def main():
    # 尝试解析命令行参数
    parser = argparse.ArgumentParser(description='将Excel数据导入到Word文档')
    parser.add_argument('--excel', '-e', help='Excel文件路径')
    parser.add_argument('--word', '-w', help='Word文件路径')
    parser.add_argument('--sheet', '-s', help='Excel工作表名称')
    parser.add_argument('--gui', action='store_true', help='使用GUI模式')
    args = parser.parse_args()
    
    # 如果指定了GUI模式或没有指定命令行参数，则使用GUI
    if args.gui or not (args.excel and args.word):
        create_gui()
        return
    
    # 命令行模式
    # 检查文件是否存在
    if not os.path.exists(args.excel):
        logger.error(f"Excel文件不存在: {args.excel}")
        return
    
    if not os.path.exists(args.word):
        logger.error(f"Word文件不存在: {args.word}")
        return
    
    # 获取字段映射
    field_mapping = get_field_mapping()
    logger.info(f"加载字段映射: {field_mapping}")
    
    # 读取Excel数据
    data = read_excel_data(args.excel, args.sheet)
    if data is None:
        logger.error("无法读取Excel数据，程序终止")
        return
    
    # 填写Word文档
    output_dir = os.path.dirname(os.path.abspath(args.excel))
    success, output_files = fill_word_document(args.word, data, field_mapping, output_dir)
    if success:
        logger.info(f"数据导入成功！生成文件: {output_files}")
    else:
        logger.error("数据导入失败！")

if __name__ == "__main__":
    main()
