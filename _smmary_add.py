import pandas as pd
import glob

# 定义文件夹路径
folder_path = 'C:/Users/jun1yin5/vsCode/summary/Eloqua_Campaign_01_99'

# 使用glob获取文件夹中所有的Excel文件路径
file_paths = glob.glob(folder_path + '/*.xlsX')

# 确保只处理7个文件
if len(file_paths) != 2:
    raise ValueError("文件夹中必须有且仅有7个Excel文件")

# 读取所有Excel文件到DataFrame列表
dataframes = [pd.read_excel(file_path, sheet_name=0) for file_path in file_paths]

# 找出所有DataFrame中相同的列名
common_columns = set(dataframes[0].columns)
for df in dataframes[1:]:
    common_columns = common_columns.intersection(set(df.columns))
common_columns = list(common_columns)

# 找出所有DataFrame中不同的列名
all_columns = set(dataframes[0].columns)
for df in dataframes[1:]:
    all_columns = all_columns.union(set(df.columns))
unique_columns = list(all_columns - set(common_columns))

# 创建一个新的DataFrame用于存储合并后的结果
merged_df = pd.DataFrame()

# 处理每个DataFrame
for df in dataframes:
    # 处理不同的列名，将它们分别放入新的列中，并填充缺失值
    for column in unique_columns:
        if column in df.columns:
            df[column + '_A'] = df[column]
            df.drop(columns=[column], inplace=True)
        else:
            df[column + '_A'] = pd.NA   # 填充缺失值

    # 合并到总的DataFrame中
    merged_df = pd.concat([merged_df, df], ignore_index=True)
merged_df.to_excel("Eloqua_Campaign_01_92.xlsx",index=False,engine='openpyxl')
print("done!")