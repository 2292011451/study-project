import pandas as pd


def csv_to_excel(csv_file_path, excel_file_path):
    """
    读取CSV文件并将其转换为Excel格式

    参数:
    csv_file_path: CSV文件路径
    excel_file_path: 输出的Excel文件路径
    """
    try:
        # 读取CSV文件
        df = pd.read_csv(csv_file_path, encoding='utf-8')

        # 将数据写入Excel文件
        with pd.ExcelWriter(excel_file_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='词汇表', index=False)

            # 获取工作表对象以便进行格式设置
            worksheet = writer.sheets['词汇表']

            # 设置列宽以适应内容
            for column in df.columns:
                max_length = max(df[column].astype(str).apply(len).max(), len(column))
                col_letter = chr(65 + df.columns.get_loc(column))  # 转换为Excel列字母
                worksheet.column_dimensions[col_letter].width = min(max_length + 2, 50)  # 最大宽度限制为50

        print(f"成功将 {csv_file_path} 转换为 {excel_file_path}")

    except FileNotFoundError:
        print(f"错误：找不到文件 {csv_file_path}")
    except Exception as e:
        print(f"转换过程中发生错误: {e}")


# 主程序
if __name__ == "__main__":
    # 定义输入和输出文件路径
    input_csv = r"D:\project\zdd\weather_draw\学位英语05.csv"
    output_excel = r"学位英语05.xlsx"

    # 执行转换
    csv_to_excel(input_csv, output_excel)
