import pandas as pd
import os
import glob

folder_name = '部门表格'
output_file_name = '全校勤工助学汇总总表.xlsx'


def process_files():
    search_path = os.path.join(folder_name, '*.xlsx')
    files = glob.glob(search_path)
    files.extend(glob.glob(os.path.join(folder_name, '*.xls')))

    if not files:
        print(f"❌ 在 '{folder_name}' 文件夹里没有找到 Excel 文件！")
        return

    all_dataframes = []

    for file in files:
        filename = os.path.basename(file)
        try:
            df_temp = pd.read_excel(file, header=None, nrows=10)
            header_row = 0
            for i in range(len(df_temp)):
                row_str = " ".join([str(x) for x in df_temp.iloc[i].values if pd.notna(x)])
                if '学号' in row_str or '姓名' in row_str:
                    header_row = i
                    break

            df = pd.read_excel(file, header=header_row, dtype=str)
            df = df.dropna(how='all')

            # ================= 终极过滤逻辑 =================
            bad_words = '合计|总计|小计|负责人|经办人|签字|审核|主管'

            # 1. 如果姓名列包含这些字眼，干掉
            if '姓名' in df.columns:
                df = df[~df['姓名'].astype(str).str.contains(bad_words, na=False)]

            # 2. 如果学号列是空的，或者包含这些字眼，干掉
            if '学号' in df.columns:
                df = df.dropna(subset=['学号'])
                df = df[~df['学号'].astype(str).str.contains(bad_words, na=False)]

            # 3. 最狠的一招：扫描所有列，只要某一行有这些字眼，整行删除！
            for col in df.columns:
                df = df[~df[col].astype(str).str.contains(bad_words, na=False)]
            # ================================================

            df['来源文件'] = filename
            all_dataframes.append(df)
            print(f"✅ 成功读取并清洗: {filename}")

        except Exception as e:
            print(f"❌ 失败！: {e}")

    if all_dataframes:
        final_df = pd.concat(all_dataframes, ignore_index=True)
        final_df.to_excel(output_file_name, index=False)
        print(f"\n🎉 完美！共提取了 {len(final_df)} 条干净的学生明细。")
        print(f"📁 已重新生成: {output_file_name}")


if __name__ == '__main__':
    process_files()
    input("\n按回车键退出...")