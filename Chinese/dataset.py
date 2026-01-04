import joblib
from transformers import BertTokenizer

# 1. 准备原始数据
raw_data = [
    {'raw_text': '这是一条测试文本', 'class': 0},
    {'raw_text': '另一条测试样本', 'class': 1}
]

# 2. 数据预处理
tokenizer = BertTokenizer.from_pretrained('bert-base-chinese')
processed_data = []
max_len = 30

for data in raw_data:
    # 编码文本
    seq = tokenizer.encode('[CLS] ' + data['raw_text'])
    if len(seq) > max_len:
        seq = seq[:max_len]
    
    # 生成扰动字典（示例：简单形近字替换）
    typo_dict = {}
    # 这里可以根据需要生成更复杂的扰动字典
    
    processed_data.append({
        'seq': seq,
        'seq_len': len(seq),
        'class': data['class'],
        'typo_dict': typo_dict,
        'similar_dict': {},  # 基于聚类的相似字
        'knowledge_dict': {}  # 基于知识的同义词
    })

# 3. 保存数据集
joblib.dump(processed_data, 'chinese_test_data.pkl')