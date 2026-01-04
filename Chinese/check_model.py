import torch

# 加载模型参数
model = torch.load('./results/teacher/all/targeted/model.pth')

# 特别打印分类层参数形状
print('分类层参数形状:')
for name, param in model.items():
    if 'proj' in name:
        print(name, param.shape)
