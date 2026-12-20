import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import os


def main():
    m_num = ['0.6', '0.65', '0.7', '0.75', '0.8']  # m值取值
    P_num = ['5', '7.5', '10', '12.5', '15', '17.5', '20']  # P值取值
    t_num = ['0.01', '0.05', '0.1']  # t值取值

    # 确保输出目录存在
    os.makedirs('deldata', exist_ok=True)

    output_xlsx = 'deldata/output.xlsx'  # 输出的Excel文件路径

    # 创建Workbook对象（只创建一次）
    wb = Workbook()
    ws = wb.active
    ws.title = "统计结果"

    # 写入表头
    ws.cell(row=1, column=1, value="m值")
    ws.cell(row=1, column=2, value="P值")
    ws.cell(row=1, column=3, value="t值")
    ws.cell(row=1, column=4, value="平均厚度(m)")
    ws.cell(row=1, column=5, value="总标准差(m)0-0.26")
    ws.cell(row=1, column=6, value="底标准差(m)0-0.22")
    ws.cell(row=1, column=7, value="边标准差(m)0.22-0.25")

    write_row = 2  # 从第2行开始写入数据

    for m in m_num:
        for p in P_num:
            for t in t_num:
                input_csv = f'data/{m}_{p}_{t}.csv'  # 输入的CSV文件路径

                try:
                    # 检查文件是否存在
                    if not os.path.exists(input_csv):
                        print(f"文件 {input_csv} 不存在，跳过")
                        continue

                    # 读取CSV文件的前五行注释
                    with open(input_csv, 'r', encoding='utf-8') as f:
                        header_lines = [next(f) for _ in range(5)]  # 读取前5行（第0~4行）

                    # 读取CSV文件的数据部分（从第6行开始）
                    df = pd.read_csv(input_csv, skiprows=5)
                    df.columns = df.columns.str.strip()  # 去除列名空格

                    # 检查列是否存在
                    column3_name = 'Z [ m ]'
                    column4_name = 'THICKNESS [ m ]'
                    if column3_name not in df.columns or column4_name not in df.columns:
                        print(f"文件 {input_csv} 中列名 {column3_name} 或 {column4_name} 不存在")
                        continue

                    # 根据第三列条件筛选数据
                    lower_threshold = 0  # 下限
                    upper_threshold = 0.26  # 上限

                    filtered_data = df[
                        (df[column3_name] > lower_threshold) &
                        (df[column3_name] < upper_threshold)
                        ]

                    if filtered_data.empty:
                        print(f"文件 {input_csv} 中没有符合条件的数据")
                        continue

                    # 计算统计量
                    avg_value = filtered_data[column4_name].mean()
                    std_value1 = filtered_data[column4_name].std()

                    # 根据第三列条件筛选数据
                    lower_threshold = 0  # 下限
                    upper_threshold = 0.22  # 上限

                    filtered_data = df[
                        (df[column3_name] > lower_threshold) &
                        (df[column3_name] < upper_threshold)
                        ]

                    std_value2 = filtered_data[column4_name].std()

                    # 根据第三列条件筛选数据
                    lower_threshold = 0.22  # 下限
                    upper_threshold = 0.25  # 上限

                    filtered_data = df[
                        (df[column3_name] > lower_threshold) &
                        (df[column3_name] < upper_threshold)
                        ]

                    std_value3 = filtered_data[column4_name].std()
                    '''print(f"\n文件: {input_csv}")
                    print(f"符合条件的统计量：")
                    print(f"平均厚度: {avg_value1:.8f} m")
                    print(f"标准差: {std_value1:.8f} m")'''

                    # 写入Excel
                    ws.cell(row=write_row, column=1, value=float(m))
                    ws.cell(row=write_row, column=2, value=float(p))
                    ws.cell(row=write_row, column=3, value=float(t))
                    ws.cell(row=write_row, column=4, value=avg_value)
                    ws.cell(row=write_row, column=5, value=std_value1)
                    ws.cell(row=write_row, column=6, value=std_value2)
                    ws.cell(row=write_row, column=7, value=std_value3)

                    write_row += 1

                except Exception as e:
                    print(f"处理文件 {input_csv} 时出错: {str(e)}")
                    continue

    # 保存Excel文件（所有数据处理完成后）
    wb.save(output_xlsx)
    print(f"\n所有结果已保存到: {output_xlsx}")


if __name__ == "__main__":
    main()