# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import io
import copy
import os

# ================= 配置区域 (保持不变) =================
# 注意：配置完全沿用之前的逻辑
MONITOR_CONFIG = {
    # === 废水 ===
    "废水总排放口": [
        (5, 2),   # 流量 -> 写入第2列
        # (15, 3),  # 工作负荷 -> 置空
        # (9, 4),   # 水温 -> 置空
        (32, 5),  # 总氮 -> 写入第5列
        (41, 6),  # 总磷 -> 写入第6列
        (23, 7)   # 氨氮 -> 写入第7列
    ],
    
    # === 废气 ===
    "ABS装置焚烧炉废气排放口": [
        (5, 2), (24, 3), (27, 4), (18, 5), (21, 6), 
        # (5, 7), 生产负荷置空
        (10, 8), (15, 9)
    ],
    "ABS装置热油加热炉烟气排放口": [
        (5, 2), (20, 3), (23, 4), (14, 5), (17, 6), 
        # (5, 7), 生产负荷置空
        (8, 8), (9, 9)
    ],
    "PDH装置废热锅炉烟气排放口": [
        (5, 2), (29, 3), (32, 4), (23, 5), (26, 6), 
        # (5, 7), 生产负荷置空
        (15, 8), (20, 9), (10, 10)
    ],
    "PDH装置加热炉烟气排放口": [
        (5, 2), (32, 3), (35, 4), (26, 5), (29, 6), 
        # (5, 7), 生产负荷置空
        (14, 8), (15, 9), (20, 10), (21, 11), (8, 12), (9, 13)
    ],
    "SAR装置尾气洗涤烟气排放口": [
        (5, 2), (19, 3), (22, 4), (13, 5), (16, 6), 
        # (5, 7), 生产负荷置空
        (10, 8)
    ],
    "SAR装置预热空气加热炉烟气排放口": [
        (5, 2), (20, 3), (23, 4), (14, 5), (17, 6), 
        # (5, 7), 生产负荷置空
        (8, 8), (9, 9)
    ],
    "丙烯腈装置废气焚烧炉烟气排放口": [
        (5, 2), (38, 3), (41, 4), (32, 5), (35, 6), 
        # (5, 7), 生产负荷置空
        (14, 8), (15, 9), (20, 10), (21, 11), (8, 12), (9, 13)
    ],
    "丙烯腈装置废液焚烧炉烟气排放口": [
        (5, 2), (44, 3), (47, 4), (38, 5), (41, 6), 
        # (5, 7), 生产负荷置空
        (14, 8), (15, 9), (20, 10), (21, 11), (8, 12), (9, 13)
    ]
}

# ================= 辅助函数 =================
def format_decimal(val):
    """转3位小数，无效值返回空"""
    if val is None: return ''
    s = str(val).strip()
    if not s or s == '--': return ''
    try:
        return "{:.3f}".format(float(s))
    except:
        return s

def read_uploaded_file(uploaded_file):
    """读取上传的文件对象 (Streamlit UploadedFile)"""
    file_name = uploaded_file.name
    ext = os.path.splitext(file_name)[1].lower()
    result = {}

    try:
        if ext in ['.xlsx', '.xls']:
            # Streamlit 上传的文件是字节流，pandas 可以直接读取
            try:
                xls = pd.ExcelFile(uploaded_file, engine='openpyxl')
            except:
                xls = pd.ExcelFile(uploaded_file) # 尝试自动推断

            for sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, header=None, dtype=str)
                result[sheet_name] = df.fillna('').values.tolist()
        else:
            # CSV 处理
            try:
                # pandas 读取 csv 字节流
                df = pd.read_csv(uploaded_file, header=None, dtype=str, encoding='gbk')
                result['CSV'] = df.fillna('').values.tolist()
            except UnicodeDecodeError:
                # 如果 GBK 失败，尝试 UTF-8
                uploaded_file.seek(0)
                df = pd.read_csv(uploaded_file, header=None, dtype=str, encoding='utf-8')
                result['CSV'] = df.fillna('').values.tolist()
    except Exception as e:
        st.error(f"读取文件 {file_name} 失败: {str(e)}")
    
    return result

def find_monitor_name_in_rows(rows):
    """寻找监控点名称"""
    for i in range(min(5, len(rows))):
        row = rows[i]
        row_str = " ".join([str(x) for x in row if x])
        for key in MONITOR_CONFIG.keys():
            if key in row_str:
                return key
    return None

def extract_data(rows, monitor_name, date_check_set):
    """解析行数据"""
    config_list = MONITOR_CONFIG.get(monitor_name)
    if not config_list: return {}

    extracted = {}
    
    # 找数据起始行
    start_idx = -1
    for i, row in enumerate(rows):
        if len(row) > 0:
            s = str(row[0]).strip()
            if len(s) >= 8 and (s.startswith('20') and ('-' in s or '/' in s)):
                start_idx = i
                break
    
    if start_idx == -1: return {}

    for row in rows[start_idx:]:
        if len(row) < 5: continue
        try:
            time_str = str(row[0]).strip()
            date_part = time_str[:10].replace('/', '-') 
            date_check_set.add(date_part)

            hour = 0
            if ' ' in time_str:
                try:
                    h_part = time_str.split(' ')[1]
                    hour = int(h_part.split(':')[0])
                except: pass
            
            if date_part not in extracted: extracted[date_part] = {}
            if hour not in extracted[date_part]: extracted[date_part][hour] = {}

            for read_col, write_col in config_list:
                read_idx = read_col - 1
                write_idx = write_col - 1
                val = ''
                if read_idx < len(row):
                    val = format_decimal(row[read_idx])
                extracted[date_part][hour][write_idx] = val
        except Exception:
            continue
            
    return extracted

# ================= Web App 主逻辑 =================
def main():
    st.set_page_config(page_title="环保数据报表生成器", layout="wide")
    
    st.title("🏭 环保数据报表自动化工具")
    st.markdown("""
    **使用步骤：**
    1. 上传所有源数据文件（支持多选）。
    2. 上传一个模板文件。
    3. 点击“开始生成”，系统将自动合并数据并提供下载。
    """)

    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("1. 上传源数据")
        uploaded_files = st.file_uploader("选择源文件 (Excel/CSV)", accept_multiple_files=True, type=['xlsx', 'xls', 'csv'])

    with col2:
        st.subheader("2. 上传模板")
        template_file = st.file_uploader("选择模板文件 (Excel)", type=['xlsx', 'xls'])

    if st.button("🚀 开始生成报表"):
        if not uploaded_files or not template_file:
            st.warning("请确保源文件和模板文件都已上传！")
            return

        with st.spinner('正在处理数据，请稍候...'):
            try:
                # === 1. 解析源数据 ===
                master_data = {}
                processed_files_log = []
                
                for uploaded_file in uploaded_files:
                    content_dict = read_uploaded_file(uploaded_file)
                    found_monitor = False
                    
                    for sheet, rows in content_dict.items():
                        if len(rows) < 2: continue
                        m_name = find_monitor_name_in_rows(rows)
                        if not m_name: continue
                        
                        found_monitor = True
                        data_map = extract_data(rows, m_name, set()) 
                        
                        for d_key, hours_data in data_map.items():
                            if d_key not in master_data: master_data[d_key] = {}
                            if m_name not in master_data[d_key]: master_data[d_key][m_name] = {}
                            for h, col_vals in hours_data.items():
                                if h not in master_data[d_key][m_name]: 
                                    master_data[d_key][m_name][h] = {}
                                master_data[d_key][m_name][h].update(col_vals)
                    
                    status = "✅ 成功" if found_monitor else "⚠️ 跳过 (未识别监控点)"
                    processed_files_log.append(f"{uploaded_file.name}: {status}")

                if not master_data:
                    st.error("未提取到任何有效数据，请检查源文件格式。")
                    st.text("\n".join(processed_files_log))
                    return

                # === 2. 解析模板 ===
                tpl_dict = read_uploaded_file(template_file)
                target_map = {} 
                for m_name in MONITOR_CONFIG.keys():
                    found = False
                    for sheet, rows in tpl_dict.items():
                        for i, row in enumerate(rows):
                            row_str = "".join([str(x) for x in row]).replace(" ", "")
                            if m_name.replace(" ", "") in row_str:
                                target_map[m_name] = (sheet, i)
                                found = True
                                break
                        if found: break

                # === 3. 生成合并数据 (修改重点在这里) ===
                all_dates = sorted(master_data.keys())
                final_sheets_data = {s: [] for s in tpl_dict.keys()}

                for date_key in all_dates:
                    day_data = master_data[date_key]
                    daily_template = copy.deepcopy(tpl_dict) # 深度复制模板
                    
                    # 填写当天数据
                    for m_name, h_data in day_data.items():
                        if m_name not in target_map: continue
                        tgt_sheet, tgt_row = target_map[m_name]
                        current_sheet_rows = daily_template[tgt_sheet]
                        
                        # 填日期
                        if len(current_sheet_rows[tgt_row]) > 0:
                            current_sheet_rows[tgt_row][0] = date_key
                        
                        # 填数据
                        fill_start = tgt_row + 3
                        for h in range(24):
                            r_idx = fill_start + h
                            while len(current_sheet_rows) <= r_idx: current_sheet_rows.append([])
                            while len(current_sheet_rows[r_idx]) < 20: current_sheet_rows[r_idx].append('')
                            
                            if h in h_data:
                                for c_idx, val in h_data[h].items():
                                    while len(current_sheet_rows[r_idx]) <= c_idx:
                                        current_sheet_rows[r_idx].append('')
                                    current_sheet_rows[r_idx][c_idx] = val
                    
                    # === 修改开始：追加到总表时的去重逻辑 ===
                    for s_name, rows in daily_template.items():
                        if s_name in final_sheets_data:
                            # 关键判断：如果是“版本”Sheet
                            if "版本" in s_name:
                                # 只有当这个Sheet还没有数据时（即第一次循环），才添加
                                if not final_sheets_data[s_name]:
                                    final_sheets_data[s_name].extend(rows)
                                # 如果已经有数据了，就不添加了（避免重复）
                            else:
                                # 其他Sheet（废气、废水等），每天都要累加
                                final_sheets_data[s_name].extend(rows)
                    # === 修改结束 ===

                # === 4. 写入内存字节流 (BytesIO) ===
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    for s_name, data_rows in final_sheets_data.items():
                        if not data_rows: data_rows = tpl_dict.get(s_name, [])
                        df_out = pd.DataFrame(data_rows)
                        df_out.to_excel(writer, sheet_name=s_name, index=False, header=False)
                
                output.seek(0)
                
                # === 5. 展示结果 ===
                st.success(f"处理完成！共合并 {len(all_dates)} 天的数据。")
                st.expander("查看处理日志").text("\n".join(processed_files_log))
                
                file_name_download = f"汇总日报表_{all_dates[0]}_{all_dates[-1]}.xlsx"
                st.download_button(
                    label="📥 点击下载最终报表",
                    data=output,
                    file_name=file_name_download,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            except Exception as e:
                st.error(f"发生错误: {str(e)}")

if __name__ == '__main__':
    main()