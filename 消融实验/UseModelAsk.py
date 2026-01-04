from math import nan
import pandas as pd
import openpyxl
from openai import OpenAI
import os
import asyncio
from concurrent.futures import ThreadPoolExecutor
import time
import sys
import io
import re

# 设置标准输出编码为 UTF-8，解决 Windows 控制台中文乱码问题
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# 配置OpenAI客户端
client = OpenAI(
    # 如果没有配置环境变量，请用阿里云百炼API Key替换：api_key="sk-xxx"
    api_key="sk-0f368e1e51674e0c9e88272a7b546835",
    base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
)

# 创建线程池执行器
executor = ThreadPoolExecutor(max_workers=3)

# 创建信号量来限制并发任务数
semaphore = asyncio.Semaphore(3)  # 默认限制为3个并发任务

def call_model_with_retry(prompt, max_retries=10):
    """
    调用模型获取结果，带重试机制
    """
    for attempt in range(max_retries):
        try:
            messages = [{"role": "user", "content": prompt}]
            completion = client.chat.completions.create(
                model="qwen-flash",  # 您可以按需更换为其它深度思考模型
                messages=messages,
                extra_body={"enable_thinking": False},
                timeout=30,  # 设置超时时间
                parallel_tool_calls=True
            )
            return completion.choices[0].message.content
        except Exception as e:
            print(f"调用模型时出错 (尝试 {attempt + 1}/{max_retries}): {e}")
            if attempt < max_retries - 1:
                # time.sleep(2 ** attempt)  # 指数退避
                continue
            else:
                print(f"错误: 模型调用失败，已重试{max_retries}次")
                return None

def save_single_row_to_excel(row_data, data2, excel_path, row_index=None):
    """
    将单行结果保存到Excel文件的指定行或追加到末尾
    """
    # 准备数据，确保类型兼容
    data = {
        'specific_dialogue_content': row_data['specific_dialogue_content'],
        'interaction_strategy': row_data['interaction_strategy'],
        'call_type': row_data['call_type'],
        'is_fraud': int(row_data['is_fraud']) if not pd.isna(row_data['is_fraud']) else 0,
        'fraud_type': row_data['fraud_type'] if not pd.isna(row_data['fraud_type']) else '',
        '模型分析结果': row_data['模型分析结果'],
        '预测结果': data2['预测结果'],
        '预测正确': data2['预测正确'],
        'AI回复': data2['AI回复']
    }
    # 检查Excel文件是否存在
    if os.path.exists(excel_path):
        try:
            # 读取现有数据
            existing_df = pd.read_excel(excel_path)
            
            if row_index is not None and 0 <= row_index < len(existing_df):
                # 如果指定了有效的行索引，则更新该行数据
                for key, value in data.items():
                    if key in existing_df.columns:
                        existing_df.at[row_index, key] = value
                print(f"已更新第 {row_index + 1} 行数据")
            elif row_index is not None and row_index >= len(existing_df):
                # 如果索引超出范围，则扩展DataFrame并更新指定行
                # 创建新的行来填充到指定索引
                while len(existing_df) <= row_index:
                    # 添加空行直到达到所需索引，确保类型兼容
                    empty_row = {}
                    for col in existing_df.columns:
                        if col == '真实欺诈标签':
                            empty_row[col] = 0  # 数值类型默认值
                        else:
                            empty_row[col] = ''  # 字符串类型默认值
                    existing_df = pd.concat([existing_df, pd.DataFrame([empty_row])], ignore_index=True)
                
                # 更新指定行的数据
                for key, value in data.items():
                    if key in existing_df.columns:
                        existing_df.at[row_index, key] = value
                print(f"已在第 {row_index + 1} 行插入数据")
            else:
                # 否则追加新行
                new_row_df = pd.DataFrame([data])
                existing_df = pd.concat([existing_df, new_row_df], ignore_index=True)
                print("数据已追加到文件末尾")
            
            # 保存更新后的数据
            existing_df.to_excel(excel_path, index=False)
        except Exception as e:
            print(f"更新数据时出错: {e}")
    else:
        # 如果文件不存在，则创建新文件
        df_new = pd.DataFrame([data])
        df_new.to_excel(excel_path, index=False)
        print(f"新文件已创建: {excel_path}")

async def process_row_with_save(row_data, index, excel_path, start_time):
    """
    异步处理单行数据并在处理完成后立即保存
    """
    # 使用信号量控制并发
    async with semaphore:
        print(f"正在处理第 {index + 1} 行数据...")
        time1 = time.time()
        print(f"第{index + 1}行数据处理时间: {time1 - start_time:.2f}秒")
        
        # 构造提示词
        prompt = f"""
        作为反诈专家，请根据以下对话内容判断是否为诈骗行为。若是诈骗，请返回True；若不是诈骗，请返回False。同时，需要从对话中提取关键信息作为判断依据。
        对话内容:
        {row_data['模型分析结果']}
        请以简洁的方式回答。
        """

        # print(f"第{index + 1}行数据处理提示词: {prompt}")
        
        data = {}
        # 使用线程池调用模型
        loop = asyncio.get_event_loop()
        model_response = await loop.run_in_executor(executor, call_model_with_retry, prompt)

        if model_response:
            pattern = r'\b(True|False)\b'
            matches = re.findall(pattern, model_response, re.IGNORECASE)

            if matches:
                predicted_result = matches[0].lower() == 'true'
                print(f"提取的判断结果: {predicted_result}")
                print(f"实际标签: {int(row_data['is_fraud'] == 1)}")
                print(f"预测正确: {predicted_result == (int(row_data['is_fraud'] == 1))}")

                # 添加新列到行数据
                data['预测结果'] = int(predicted_result)
                data['预测正确'] = int(predicted_result == (int(row_data['is_fraud'] == 1)))
                data['AI回复'] = model_response
            else:
                print("未找到True或False判断结果")
                # 即使没有找到结果，也要添加空值以保持列数一致
                data['预测结果'] = ''
                data['预测正确'] = False
                data['AI回复'] = model_response
            
            # print(f"第{index + 1}行数据处理结果: {row_data}")
            # 立即保存结果到对应行
            save_single_row_to_excel(row_data, data, excel_path, index)
        
        # 返回处理结果
        return {
            'index': index,
            'original_data': row_data,
            'model_response': model_response
        }

async def main(max_concurrent_tasks=3):
    # 更新信号量的并发数
    global semaphore
    semaphore = asyncio.Semaphore(max_concurrent_tasks)
    
    # 读取清洗后的测试集数据
    csv_path = r"F:\深圳大学\大四\自然语言处理\大作业\code2\生成文件3\集合.xlsx"
    excel_path = r"F:\深圳大学\大四\自然语言处理\大作业\code2\生成文件3\模型判断结果.xlsx"
    
    if not os.path.exists(csv_path):
        print(f"文件不存在: {csv_path}")
        return
    
    try:
        df = pd.read_excel(csv_path)
        print(f"成功读取数据，共 {len(df)} 行")
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return
    
    if not os.path.exists(excel_path):
        empty_df = pd.DataFrame(columns=df.columns.tolist() + ['预测结果', '预测正确', 'AI回复'])
        empty_df.to_excel(excel_path, index=False)
        print(f"新文件已创建: {excel_path}")
    try:
        df1 = pd.read_excel(excel_path)
        print(f"成功读取数据，共 {len(df1)} 行")
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return
    
    # 处理前10行数据作为示例（您可以根据需要调整）
    num_rows_to_process = [0,17000]
    print(f"开始处理第 {num_rows_to_process[0]} 行数据到第 {num_rows_to_process[1]} 行数据...")

    # 并行执行所有任务
    start_time = time.time()

    # 创建任务列表
    tasks = []
    for i in range(num_rows_to_process[0], num_rows_to_process[1]):
        if (i in df1.index and not pd.isna(df1.at[i, '模型分析结果'])) or i not in df.index:
            continue
        task = process_row_with_save(df.iloc[i], i, excel_path, start_time)
        tasks.append(task)
    
    results = await asyncio.gather(*tasks, return_exceptions=True)
    end_time = time.time()
    
    print(f"处理完成，耗时: {end_time - start_time:.2f} 秒")
    
    # 统计成功和失败的数量
    successful_results = [r for r in results if not isinstance(r, Exception)]
    failed_results = [r for r in results if isinstance(r, Exception)]
    
    print(f"成功处理: {len(successful_results)} 行")
    print(f"处理失败: {len(failed_results)} 行")
    
    # 显示部分结果
    print("\n部分结果预览:")
    for i, result in enumerate(successful_results[:3]):  # 显示前3个成功结果
        if not isinstance(result, Exception):
            print(f"\n--- 结果 {i+1} (第{result['index']+1}行) ---")
            print(f"模型响应: {result['model_response']}")

if __name__ == "__main__":
    asyncio.run(main())
