import pandas as pd
import matplotlib.pyplot as plt
import openpyxl

# 设置中文显示
plt.rcParams["font.family"] = ["SimHei", "WenQuanYi Micro Hei", "Heiti TC"]
plt.rcParams["axes.unicode_minus"] = False

def get_excel_sheet_count(file_path):
    """
    获取Excel文件中的工作表数量
    :param file_path: Excel文件路径
    :return: 工作表数量
    """
    try:
        # 处理.xlsx格式
        workbook = openpyxl.load_workbook(file_path, read_only=True)
        sheet_count = len(workbook.sheetnames)
        workbook.close()  # 关闭工作簿释放资源
        return sheet_count
    except FileNotFoundError:
        print(f"错误：文件 '{file_path}' 不存在")
        return 0
    except Exception as e:
        print(f"读取文件时出错：{str(e)}")
        return 0

def createImg(file_path,sheet_no):
    """
    获取Excel sheet的序号进行图片生成
    :param sheet_no: sheet表的序号
    说明： 
        1. 标题 第一行第一列  第二列以下为数据值
        2. 第二列 上限，第三列 下限 第五列 x轴单位，第六列 y轴单位
        3. x轴单位数据为空时过滤
    """
    try:
        # 读取Excel数据，不将任何列作为索引，只读取A到E列
        df = pd.read_excel(file_path, sheet_name=sheet_no, header=None, usecols="A:E")
        
        # 提取表标题（第一列第一行的值）
        table_title = df.iloc[0, 0]
        
        # 提取列名（第一行数据）
        column_names = df.iloc[0, :].tolist()
        
        # 提取数据部分（从第二行开始），并重新设置列名
        data_rows = df.iloc[1:].copy()
        data_rows.columns = column_names
        
        # 转换数据类型为数值型（排除日期列）
        for col in [0, 1, 2, 4]:  # 第一列、第二列、第三列、第五列转换为数值
            data_rows[column_names[col]] = pd.to_numeric(data_rows[column_names[col]], errors='coerce')
        
        # 过滤掉日期为空的数据行
        valid_data = data_rows.dropna(subset=[column_names[3]]).copy()
        
        # 显示处理后的数据，确认正确性
        print(f"表标题: {table_title}")
        print("数据列名:", column_names)
        print("有效数据内容:")
        print(valid_data)
        
        # 创建图表
        fig= plt.figure(figsize=(12, 6))
        fig.patch.set_facecolor("#D2CAF3") 
        # plt.set_facecolor("#3F3858")
        # 绘制第一列数据折线
        plt.plot(valid_data.index, valid_data[column_names[0]], 
                marker='o', color='orange', label=column_names[0], 
                linewidth=2, markersize=6)
        
        # 绘制上限和下限参考线
        plt.plot(valid_data.index, valid_data[column_names[1]], 
                'r--', label=column_names[1], linewidth=3)
        plt.plot(valid_data.index, valid_data[column_names[2]], 
                'g--', label=column_names[2], linewidth=3)
        
        # 添加日期标签（使用第四列的值作为x轴标签）
        plt.xticks(valid_data.index, valid_data[column_names[3]], rotation=45)
        
        # 设置标题和坐标轴标签
        plt.title(f'{table_title}', fontsize=16)
        plt.xlabel(column_names[3], fontsize=12)  # x轴标签使用日期列名
        plt.ylabel(column_names[4], fontsize=12)  # y轴标签使用y轴数值列名
        
        # 计算x轴范围（使用索引）
        if not valid_data.empty:
            min_x = valid_data.index.min() - 0.5
            max_x = valid_data.index.max() + 0.5
            
            # 计算y轴范围（包含所有数据线和上下限）
            all_values = pd.concat([
                valid_data[column_names[0]],
                valid_data[column_names[1]],
                valid_data[column_names[2]],
                valid_data[column_names[4]]
            ]).dropna()
            
            if not all_values.empty:
                min_y = all_values.min()
                max_y = all_values.max()
                y_margin = (max_y - min_y) * 0.1  
                plt.xlim(min_x, max_x)
                plt.ylim(min_y - y_margin, max_y + y_margin)
        
        # 添加网格线
        plt.grid(True, linestyle='--', alpha=0.7)
        
        # 添加图例
        plt.legend()
        
        # 调整布局，防止标签被截断
        plt.tight_layout()
        
        # 保存图表
        print(f"{sheet_no}.png 生成完成") 
        plt.savefig(str(sheet_no)+".png", dpi=300, bbox_inches='tight')
        plt.close()  
        
        # 显示图表
        # plt.show()

    except FileNotFoundError:
        print(f"错误：找不到文件 {file_path}，请检查文件路径是否正确")
    except IndexError as e:
        print(f"索引错误：{str(e)}，请确保Excel文件至少包含5列数据")
    except Exception as e:
        print(f"发生错误：{str(e)}")
        print("请确保Excel文件格式符合要求：第一列第一行为表标题，第二至五列第一行为列名，从第二行开始为数据")

if __name__ == "__main__":
    excel_file = "data.xlsx"  
    count = get_excel_sheet_count(excel_file)
    if count > 0:
        print(f"Excel文件 '{excel_file}' 中共有 {count} 个工作表")
        i=0
        while i < count:
            createImg(excel_file,i)
            i=i+1