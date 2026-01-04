import os
import pandas as pd
from openpyxl import load_workbook
from copy import copy

def write_to_file(results, count, first_write=False):
    # 检查文件是否存在
    output_file = './生成文件/训练集结果_带预测.xlsx'            
    file_exists = os.path.exists(output_file)

    if file_exists:
        print(f"文件 {output_file} 已存在，将追加数据...")
        data_rows = results
        try:
            # 检查是否有临时文件存在（表示文件被其他程序占用）
            temp_file = './生成文件/~$训练集结果_带预测.xlsx'
            if os.path.exists(temp_file):
                print("警告：检测到Excel文件可能正在被其他程序占用")
            
            # 使用openpyxl加载现有工作簿，保持原有格式
            book = load_workbook(output_file, keep_vba=False)
            sheet = book.active  # 获取活动工作表
            
            # 获取现有行数
            start_row = sheet.max_row
            print(f"现有文件有 {start_row} 行数据，将从第 {start_row+1} 行开始追加")
            
            # 获取第一行（标题行）的样式作为参考
            style_reference = {}
            if start_row > 0:
                for col in range(1, sheet.max_column + 1):
                    cell = sheet.cell(row=1, column=col)  # 从标题行获取样式
                    # 直接复制样式对象
                    style_reference[col] = {
                        'font': copy(cell.font) if cell.font else None,
                        'fill': copy(cell.fill) if cell.fill else None,
                        'border': copy(cell.border) if cell.border else None,
                        'alignment': copy(cell.alignment) if cell.alignment else None,
                        'number_format': cell.number_format
                    }
            
            # 追加新数据行，并保持格式
            for row_idx, row_data in enumerate(data_rows, start_row+1):
                # 追加行
                sheet.append(row_data)
                # 应用样式到新添加的行
                for col_idx, value in enumerate(row_data, 1):  # 从1开始而不是2
                    cell = sheet.cell(row=row_idx, column=col_idx)
                    # 应用参考样式
                    if col_idx in style_reference:
                        ref_style = style_reference[col_idx]
                        # 创建新的样式对象而不是直接修改现有对象
                        if ref_style['font']:
                            cell.font = copy(ref_style['font'])
                        if ref_style['fill']:
                            cell.fill = copy(ref_style['fill'])
                        if ref_style['border']:
                            cell.border = copy(ref_style['border'])
                        if ref_style['alignment']:
                            new_alignment = copy(ref_style['alignment'])
                            new_alignment.wrap_text = True  # 启用自动换行
                            cell.alignment = new_alignment
                        else:
                            # 如果没有对齐样式，创建一个新的并启用自动换行
                            from openpyxl.styles import Alignment
                            cell.alignment = Alignment(wrap_text=True)
                        cell.number_format = ref_style['number_format']
                    else:
                        # 如果没有参考样式，至少设置自动换行
                        from openpyxl.styles import Alignment
                        if cell.alignment:
                            new_alignment = copy(cell.alignment)
                            new_alignment.wrap_text = True
                            cell.alignment = new_alignment
                        else:
                            cell.alignment = Alignment(wrap_text=True)
            
            # 保存工作簿
            book.save(output_file)
            
            print(f"已追加 {len(data_rows)} 条数据到现有文件")
            print(f"追加后文件总行数: {sheet.max_row}")
        except PermissionError: 
            print("文件被其他程序占用，无法追加数据")
            # 尝试生成带时间戳的备份文件
            import time
            timestamp = time.strftime("%Y%m%d_%H%M%S")
            backup_file = f'./生成文件/训练集结果_带预测_{timestamp}.xlsx'
            with pd.ExcelWriter(backup_file, engine='openpyxl') as writer:
                pd.DataFrame(results).to_excel(writer, sheet_name='Sheet1', index=False)
            print(f"已创建备份文件: {backup_file}")
        except Exception as e:
            print(f"追加数据时出错: {e}")
            print("使用备选方案重新写入文件...")
            try:
                # 备选方案：读取现有数据并合并新数据
                existing_df = pd.read_excel(output_file)
                new_df = pd.DataFrame(data_rows)
                combined_df = pd.concat([existing_df, new_df], ignore_index=True)
                
                with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                    combined_df.to_excel(writer, sheet_name='Sheet1', index=False)
                
                print(f"已通过备选方案追加 {len(data_rows)} 条数据到现有文件")
            except Exception as e2:
                print(f"备选方案也失败了: {e2}")
                # 如果所有方法都失败，则创建新文件
                with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                    pd.DataFrame(results).to_excel(writer, sheet_name='Sheet1', index=False)
                print(f"已创建新文件，包含 {len(results)} 行数据（含表头）")
    else:
        print(f"文件 {output_file} 不存在，将创建新文件...")
        # 写入模式：包含表头
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            pd.DataFrame(results).to_excel(writer, sheet_name='Sheet1', index=False)
        print(f"已创建新文件，包含 {len(results)} 行数据（含表头）")

    print(f"处理范围：第 {count-len(results)+1} 到第 {count} 行")
    print(f"实际处理了 {len(results)} 条数据")
