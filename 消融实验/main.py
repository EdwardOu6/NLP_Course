import os
from openai import OpenAI
import csv
import re
# 设置控制台编码为UTF-8，解决中文乱码问题
import sys
import pandas as pd
import codecs
from openpyxl import load_workbook
from write_to_file import write_to_file
from copy import copy

# 设置标准输出编码
if sys.stdout.encoding != 'utf-8':
    sys.stdout.reconfigure(encoding='utf-8')

client = OpenAI(
    # 若没有配置环境变量，请用百炼API Key将下行替换为：api_key="sk-xxx",
    # api_key=os.getenv("DASHSCOPE_API_KEY"),
    api_key="sk-0f368e1e51674e0c9e88272a7b546835",
    base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
)


# 设置处理范围
range_start, range_end = 12181, 13640 # 往前推，如上一个[11, 15], 则下一个[16, 20]
print(f"处理范围：第 {range_start} 到第 {range_end} 行")

# 读取CSV文件并处理数据
results = []  # 存储所有处理结果

# 定义一个函数来使用正确的编码读取CSV文件
def read_csv_file(file_path):
    # 首先尝试GBK编码（针对测试集文件）
    try:
        with codecs.open(file_path, 'r', encoding='gbk') as file:
            reader = csv.reader(file)
            rows = list(reader)
            print(f"成功使用 GBK 编码读取文件: {file_path}")
            return rows
    except UnicodeDecodeError:
        pass
    
    # 如果GBK失败，尝试UTF-8编码
    try:
        with codecs.open(file_path, 'r', encoding='utf-8') as file:
            reader = csv.reader(file)
            rows = list(reader)
            print(f"成功使用 UTF-8 编码读取文件: {file_path}")
            return rows
    except UnicodeDecodeError:
        pass
    
    # 如果都失败了，抛出异常
    raise Exception(f"无法使用常见编码读取文件: {file_path}")

# 读取测试集文件
try:
    rows = read_csv_file('./生成文件/训练集结果_清洗后.csv')
except Exception as e:
    print(f"读取文件时出错: {e}")
    sys.exit(1)

# 处理数据
count = 0
first_write = False
for row in rows:
    count += 1
    if count < range_start or count > range_end:
        continue
    print(f"处理第 {count} 行数据...")
    if count == 1:
        # 保存表头并添加新列
        header = row + ['预测结果', '预测正确', 'AI回复']
        results.append(header)
        continue
    text, result = row[0], row[3]

    completion = client.chat.completions.create(
        # 模型列表：https://help.aliyun.com/zh/model-studio/getting-started/models
        model="qwen-plus-0112",
        messages=[
            {"role": "system", "content": "你是一个反诈专家，请根据以下对话内容，判断对话是否为诈骗。是诈骗返回True，不是诈骗返回False。并给出依据"},
            {"role": "user", "content": text},
        ],
        # Qwen3模型通过enable_thinking参数控制思考过程（开源版默认True，商业版默认False）
        # 使用Qwen3开源版模型时，若未启用流式输出，请将下行取消注释，否则会报错
        # extra_body={"enable_thinking": False},
    )

    # 获取响应内容
    response = completion.choices[0].message.content
    # print("AI回复内容：")
    # print(response)
    
    # 使用正则表达式匹配True或False
    # 匹配模式：不区分大小写，匹配True或False
    pattern = r'\b(True|False)\b'
    matches = re.findall(pattern, response, re.IGNORECASE)
    
    if matches:
        predicted_result = matches[0].lower() == 'true'
        print(f"提取的判断结果: {predicted_result}")
        print(f"实际标签: {result}")
        print(f"预测正确: {predicted_result == (result.lower() == 'true')}")
        
        # 添加新列到行数据
        row.append(predicted_result)
        row.append(predicted_result == (result.lower() == 'true'))
        row.append(response)
    else:
        print("未找到True或False判断结果")
        # 即使没有找到结果，也要添加空值以保持列数一致
        row.append('')
        row.append(False)
        row.append(response)
    
    results.append(row)
    if count % 10 == 0:
        write_to_file(results, count, first_write)
        results.clear()
        first_write = False
    
    print("\n" + "="*50 + "\n")

# # 处理剩余数据
if len(results) > 1:  # 除了表头外还有数据
    write_to_file(results, count, first_write)
# 检查文件是否存在
# output_file = './生成文件/训练集结果_带预测.xlsx'            
# file_exists = os.path.exists(output_file)

# if file_exists:
#     print(f"文件 {output_file} 已存在，将追加数据...")
#     # 追加模式：只写入数据行，不写入表头
#     data_rows = results[1:]  # 跳过表头
#     try:
#         # 检查是否有临时文件存在（表示文件被其他程序占用）
#         temp_file = './生成文件/~$训练集结果_带预测.xlsx'
#         if os.path.exists(temp_file):
#             print("警告：检测到Excel文件可能正在被其他程序占用")
        
#         # 使用openpyxl加载现有工作簿，保持原有格式
#         book = load_workbook(output_file, keep_vba=False)
#         sheet = book.active  # 获取活动工作表
        
#         # 获取现有行数
#         start_row = sheet.max_row
#         print(f"现有文件有 {start_row} 行数据，将从第 {start_row+1} 行开始追加")
        
#         # 获取第一行（标题行）的样式作为参考
#         style_reference = {}
#         if start_row > 0:
#             for col in range(1, sheet.max_column + 1):
#                 cell = sheet.cell(row=1, column=col)  # 从标题行获取样式
#                 # 直接复制样式对象
#                 style_reference[col] = {
#                     'font': copy(cell.font) if cell.font else None,
#                     'fill': copy(cell.fill) if cell.fill else None,
#                     'border': copy(cell.border) if cell.border else None,
#                     'alignment': copy(cell.alignment) if cell.alignment else None,
#                     'number_format': cell.number_format
#                 }
        
#         # 追加新数据行，并保持格式
#         for row_idx, row_data in enumerate(data_rows, start_row+1):
#             # 追加行
#             sheet.append(row_data)
#             # 应用样式到新添加的行，包括自动换行
#             for col_idx, value in enumerate(row_data, 1):  # 从1开始而不是2
#                 cell = sheet.cell(row=row_idx, column=col_idx)
#                 # 应用参考样式
#                 if col_idx in style_reference:
#                     ref_style = style_reference[col_idx]
#                     # 创建新的样式对象而不是直接修改现有对象
#                     if ref_style['font']:
#                         cell.font = copy(ref_style['font'])
#                     if ref_style['fill']:
#                         cell.fill = copy(ref_style['fill'])
#                     if ref_style['border']:
#                         cell.border = copy(ref_style['border'])
#                     if ref_style['alignment']:
#                         new_alignment = copy(ref_style['alignment'])
#                         new_alignment.wrap_text = True  # 启用自动换行
#                         cell.alignment = new_alignment
#                     else:
#                         # 如果没有对齐样式，创建一个新的并启用自动换行
#                         from openpyxl.styles import Alignment
#                         cell.alignment = Alignment(wrap_text=True)
#                     cell.number_format = ref_style['number_format']
#                 else:
#                     # 如果没有参考样式，至少设置自动换行
#                     from openpyxl.styles import Alignment
#                     if cell.alignment:
#                         new_alignment = copy(cell.alignment)
#                         new_alignment.wrap_text = True
#                         cell.alignment = new_alignment
#                     else:
#                         cell.alignment = Alignment(wrap_text=True)
        
#         # 保存工作簿
#         book.save(output_file)
        
#         print(f"已追加 {len(data_rows)} 条数据到现有文件")
#         print(f"追加后文件总行数: {sheet.max_row}")
#     except PermissionError: 
#         print("文件被其他程序占用，无法追加数据")
#         # 尝试生成带时间戳的备份文件
#         import time
#         timestamp = time.strftime("%Y%m%d_%H%M%S")
#         backup_file = f'./生成文件/训练集结果_带预测_{timestamp}.xlsx'
#         with pd.ExcelWriter(backup_file, engine='openpyxl') as writer:
#             pd.DataFrame(results).to_excel(writer, sheet_name='Sheet1', index=False)
#         print(f"已创建备份文件: {backup_file}")
#     except Exception as e:
#         print(f"追加数据时出错: {e}")
#         print("使用备选方案重新写入文件...")
#         try:
#             # 备选方案：读取现有数据并合并新数据
#             existing_df = pd.read_excel(output_file)
#             new_df = pd.DataFrame(data_rows)
#             combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            
#             with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
#                 combined_df.to_excel(writer, sheet_name='Sheet1', index=False)
            
#             print(f"已通过备选方案追加 {len(data_rows)} 条数据到现有文件")
#         except Exception as e2:
#             print(f"备选方案也失败了: {e2}")
#             # 如果所有方法都失败，则创建新文件
#             with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
#                 pd.DataFrame(results).to_excel(writer, sheet_name='Sheet1', index=False)
#             print(f"已创建新文件，包含 {len(results)} 行数据（含表头）")
# else:
#     print(f"文件 {output_file} 不存在，将创建新文件...")
#     # 写入模式：包含表头
#     with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
#         pd.DataFrame(results).to_excel(writer, sheet_name='Sheet1', index=False)
#     print(f"已创建新文件，包含 {len(results)} 行数据（含表头）")

# print(f"处理范围：第 {range_start} 到第 {range_end} 行")
# print(f"实际处理了 {len(results)-1} 条数据")

