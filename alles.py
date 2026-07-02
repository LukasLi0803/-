import re
import sys
import pandas as pd

# =====================================================================
# 🟢【参数配置区】—— 以后换了新文件、新列名，只改这里即可！
# =====================================================================

# 1. 文件的名字
FILE_A_PATH = "correct.xlsx"  # 表A（基准表/正确数据表）
FILE_B_PATH = "system.xlsx"  # 表B（待比对的系统表/其他数据表）
OUTPUT_FILE = "核算项目比对结果.xlsx"  # 最终输出的差异文件名

# 2. 表A（基准表）的结构配置
TABLE_A_HEADER_ROW = 0  # 表头在第几行？0代表第1行，1代表第2行
TABLE_A_KEY_COL = "科目编码"  # 用于关联的唯一编号列名
TABLE_A_COMPARE_COL = "通用辅助核算（全局级）"  # 需要比对的辅助核算列名

# 3. 表B（系统表）的结构配置
TABLE_B_HEADER_ROW = 1  # 表头在第几行？0代表第1行，1代表第2行
TABLE_B_KEY_COL = "编码"  # 用于关联的唯一编号列名
TABLE_B_COMPARE_COL = "辅助核算"  # 需要比对的辅助核算列名

# 4. 业务同义词映射表（可无限追加）
# 格式为：{"表格中可能出现的旧词": "统一转换后的新词"}
SYNONYM_MAP = {
    "客商": "业务伙伴",
    "供应商": "业务伙伴",
    "客户": "业务伙伴",
    "安全生产费":"安全生产费项目",
    "税目":"税率"
}


# =====================================================================
# ⚙️【核心业务逻辑区】—— 以下内容无需关心，请勿随意修改
# =====================================================================

def normalize_project_name(text, synonym_dict):
    """通用的强力文本清洗与标准化函数"""
    if pd.isna(text) or str(text).strip() == "" or str(text).strip().lower() == "否":
        return ""

    # 1. 将所有可能的分隔符（包含 * 和 | 以及各类空格、标点）全部强制粉碎替换为标准逗号
    clean_text = re.sub(r"[\*\-\/\\、，,\|\s]+", ",", str(text))

    # 2. 切分成独立的词组列表，并去除每个词前后的看不见的空格
    raw_parts = [p.strip() for p in clean_text.split(",") if p.strip()]

    final_parts = []
    for part in raw_parts:
        # 3. 根据配置的同义词字典进行自动映射替换
        if part in synonym_dict:
            part = synonym_dict[part]

        if part:
            final_parts.append(part)

    # 4. 无视顺序，对核心词组进行字母/汉字拼音排序
    final_parts.sort()

    # 5. 重新拼接成标准比对文本
    return ",".join(final_parts)


def main():
    print("🔍 正在加载数据并自动诊断表头...")

    try:
        # 读取表A并定位
        df_a_raw = pd.read_excel(FILE_A_PATH, header=TABLE_A_HEADER_ROW, dtype=str)
        # 读取表B并定位
        df_b_raw = pd.read_excel(FILE_B_PATH, header=TABLE_B_HEADER_ROW, dtype=str)
    except FileNotFoundError as e:
        print(f"❌ 错误：找不到文件，请检查文件名是否正确。具体错误：{e}")
        return
    except PermissionError:
        print(f"❌ 错误：无法读取文件，请确认源文件或者【{OUTPUT_FILE}】是否在 Excel 中被打开！请关闭后再试。")
        return

    # 检查列名是否存在
    for col, df, label in [
        (TABLE_A_KEY_COL, df_a_raw, "表A主键"),
        (TABLE_A_COMPARE_COL, df_a_raw, "表A核算列"),
        (TABLE_B_KEY_COL, df_b_raw, "表B主键"),
        (TABLE_B_COMPARE_COL, df_b_raw, "表B核算列")
    ]:
        if col not in df.columns:
            print(f"❌ 错误：在配置的表格里找不到【{label}】对应的列名: '{col}'")
            print(f"   --> 该表实际拥有的列名为: {df.columns.tolist()}\n")
            print("💡 请核对代码顶部的【参数配置区】是否与 Excel 真实列名完全一致。")
            return

    # 抽取关键列并统一规范列名
    df_a = df_a_raw[[TABLE_A_KEY_COL, TABLE_A_COMPARE_COL]].copy()
    df_a.columns = ["编号", "辅助核算_表A"]

    df_b = df_b_raw[[TABLE_B_KEY_COL, TABLE_B_COMPARE_COL]].copy()
    df_b.columns = ["编号", "辅助核算_表B"]

    # 执行文本标准化
    print("🧹 正在进行深度清洗、消除星号/竖线、合并同义词...")
    df_a["标准化_表A"] = df_a["辅助核算_表A"].apply(lambda x: normalize_project_name(x, SYNONYM_MAP))
    df_b["标准化_表B"] = df_b["辅助核算_表B"].apply(lambda x: normalize_project_name(x, SYNONYM_MAP))

    # 智能外连接合并比对
    print("🤖 正在跨表比对差异...")
    merged = pd.merge(df_a, df_b, on="编号", how="outer")

    # 条件判断
    condition_diff = (merged["标准化_表A"] != merged["标准化_表B"]) & (merged["标准化_表A"] != "") & (
                merged["标准化_表B"] != "")
    condition_missing_in_b = ((merged["标准化_表B"] == "") | merged["标准化_表B"].isna()) & (merged["标准化_表A"] != "")
    condition_extra_in_b = ((merged["标准化_表A"] == "") | merged["标准化_表A"].isna()) & (merged["标准化_表B"] != "")

    # 标签映射 —— 🔴 此处已精准修复之前的多列定位手误
    merged["比对结果"] = "完全一致"
    merged.loc[condition_diff, "比对结果"] = "项目内容不匹配"
    merged.loc[condition_missing_in_b, "比对结果"] = "表B缺失此编码"
    merged.loc[condition_extra_in_b, "比对结果"] = "表B多出此编码"

    # 过滤出不一致的内容并整理结构
    result = merged[merged["比对结果"] != "完全一致"]
    final_cols = ["编号", "辅助核算_表A", "辅助核算_表B", "比对结果"]
    result = result[final_cols]

    # 保存文件
    if not result.empty:
        try:
            result.to_excel(OUTPUT_FILE, index=False)
            print(f"🎉 比对完成！完美消除了星号和同义词噪音。发现 {len(result)} 处真正的差异，结果已保存至：{OUTPUT_FILE}")
        except PermissionError:
            print(f"❌ 写入失败：请关闭电脑里正开着的【{OUTPUT_FILE}】Excel文件，然后重新运行代码！")
    else:
        print("🎉 太棒了！两份文件在当前规则下完全一致，无任何差异！")


if __name__ == "__main__":
    main()