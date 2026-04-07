import pandas as pd
import re
import openpyxl
from datetime import datetime, timedelta
import io
import streamlit as st
import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ================= 网页基础设置 =================
st.set_page_config(page_title="每日简报自动生成系统", page_icon="📝", layout="centered")


def process_weighing_data(weighing_file):
    """计算污水外运量数据"""
    try:
        df = pd.read_excel(weighing_file)
        df_filtered = df[df['行政区域'].fillna('') != '白云区']
        df_filtered = df_filtered[df_filtered['收集者'].fillna('').str.contains('环投环境')]

        total = df_filtered['垃圾重量'].sum()
        to_hf = df_filtered[df_filtered['货物去向'].fillna('').str.contains('兴丰')]['垃圾重量'].sum()
        to_power = total - to_hf
        return round(total, 2), round(to_hf, 2), round(to_power, 2)
    except Exception as e:
        st.error(f"❌ 读取称重数据失败: {e}")
        return 0, 0, 0


def extract_float(pattern, text):
    match = re.search(pattern, text)
    return float(match.group(1)) if match else 0.0


def get_row_by_keywords(sheet, keywords_list, default_row):
    for r in range(1, sheet.max_row + 1):
        row_text = "".join(
            [str(sheet.cell(r, c).value) for c in range(1, sheet.max_column + 1) if sheet.cell(r, c).value])
        row_text = row_text.replace(' ', '').replace('\n', '')
        for kw in keywords_list:
            if kw in row_text: return r
    return default_row


def inject_manual_data(sheet, keywords_list, value, start_row=1, end_row=None):
    max_r = end_row or sheet.max_row
    for r in range(start_row, max_r + 1):
        row_text = "".join(
            [str(sheet.cell(r, c).value) for c in range(1, sheet.max_column + 1) if sheet.cell(r, c).value])
        row_text = row_text.replace(' ', '').replace('\n', '')
        for kw in keywords_list:
            if kw in row_text:
                for search_r in range(r, min(r + 4, sheet.max_row + 1)):
                    for c in range(1, sheet.max_column + 1):
                        cell = sheet.cell(search_r, c)
                        if str(cell.value).strip() in ['0', '0.0', '0吨', '0方', '0.00']:
                            cell.value = value
                            return True
    return False


def copy_system_data_sequential(raw_sheet, tmpl_sheet):
    title_val = None
    for r in range(1, 4):
        for c in range(1, 5):
            val = str(raw_sheet.cell(r, c).value)
            if "生产运营情况" in val:
                title_val = val
                break
        if title_val: break

    if title_val:
        for r in range(1, 4):
            for c in range(1, 5):
                if "生产运营情况" in str(tmpl_sheet.cell(r, c).value):
                    tmpl_sheet.cell(r, c).value = title_val
                    break

    tmpl_search_start = 1
    for raw_r in range(1, raw_sheet.max_row + 1):
        numbers, texts = [], []
        for c in range(1, raw_sheet.max_column + 1):
            val = raw_sheet.cell(raw_r, c).value
            if val is None: continue
            if isinstance(val, (int, float)):
                numbers.append(val)
            elif isinstance(val, str):
                clean_str = val.strip()
                try:
                    num_val = float(clean_str.replace(',', ''))
                    numbers.append(num_val)
                except ValueError:
                    clean_str_no_space = clean_str.replace(' ', '').replace('\n', '')
                    if len(clean_str_no_space) > 1:
                        texts.append(clean_str_no_space)

        if numbers and texts:
            best_label = texts[-1]
            p_raw = re.match(r'^(\d+(?:\.\d+)*)[-－—_~、.]', best_label)
            raw_prefix = p_raw.group(1) if p_raw else None

            found_tmpl_r = -1
            for t_r in range(tmpl_search_start, tmpl_sheet.max_row + 1):
                row_match = False
                for c in range(1, tmpl_sheet.max_column + 1):
                    t_val_raw = tmpl_sheet.cell(t_r, c).value
                    if not isinstance(t_val_raw, str): continue
                    t_val = t_val_raw.replace(' ', '').replace('\n', '')
                    if len(t_val) < 2: continue

                    if raw_prefix:
                        p_tmpl = re.match(r'^(\d+(?:\.\d+)*)[-－—_~、.]', t_val)
                        if p_tmpl and p_tmpl.group(1) == raw_prefix:
                            row_match = True
                            break
                    else:
                        if best_label in t_val or t_val in best_label:
                            row_match = True
                            break
                if row_match:
                    found_tmpl_r = t_r
                    break

            if found_tmpl_r != -1:
                num_idx = 0
                for c in range(1, tmpl_sheet.max_column + 1):
                    cell = tmpl_sheet.cell(found_tmpl_r, c)
                    if str(cell.value).strip() in ['0', '0.0', '0.00']:
                        cell.value = numbers[num_idx]
                        num_idx += 1
                        if num_idx >= len(numbers): break
                tmpl_search_start = found_tmpl_r + 1


def fix_bottom_paragraphs(raw_sheet, tmpl_sheet, tot_sewage, to_hf, to_pwr, hf_data):
    boiler_str, turbine_str, date_str = None, None, ""
    for c in range(1, 5):
        val = str(raw_sheet.cell(1, c).value)
        if "生产运营情况" in val:
            match = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', val)
            if match: date_str = f"{int(match.group(2))}月{int(match.group(3))}日"
            break

    for r in range(1, raw_sheet.max_row + 1):
        for c in range(1, raw_sheet.max_column + 1):
            val = str(raw_sheet.cell(r, c).value)
            if "锅炉总数" in val: boiler_str = raw_sheet.cell(r, c).value
            if "汽机总数" in val: turbine_str = raw_sheet.cell(r, c).value

    for r in range(1, tmpl_sheet.max_row + 1):
        for c in range(1, tmpl_sheet.max_column + 1):
            cell = tmpl_sheet.cell(r, c)
            val = cell.value
            if isinstance(val, str):
                if "锅炉总数" in val and boiler_str:
                    cell.value = boiler_str
                    continue
                if "汽机总数" in val and turbine_str:
                    cell.value = turbine_str
                    continue
                new_val = val
                changed = False
                if "污水" in new_val or "转运" in new_val or "环服" in new_val:
                    if date_str: new_val = re.sub(r'[0O零]+月[0O零]+日', date_str, new_val)
                    rules = [
                        (r'(污水外运量共计[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{tot_sewage}\\2'),
                        (r'(其中去环服[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{to_hf}\\2'),
                        (r'(去电厂[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{to_pwr}\\2'),
                        (r'(污水共计[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("总量", 0)}\\2'),
                        (r'(接收环境集团.*?[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{to_hf}\\2'),
                        (r'(白云区[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("白云区", 0)}\\2'),
                        (r'(人和镇[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("人和镇", 0)}\\2'),
                        (r'(天河城管局[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("天河城管", 0)}\\2'),
                        (r'(九龙镇[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("九龙镇", 0)}\\2'),
                        (r'(太和镇[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("太和镇", 0)}\\2'),
                        (r'(云埔街道[：:]?\s*)[0\.]+(\s*吨)', f'\\g<1>{hf_data.get("云埔街道", 0)}\\2'),
                    ]
                    for pattern, repl in rules:
                        new_val = re.sub(pattern, repl, new_val)
                    changed = True
                if changed: cell.value = new_val


# ================= 网页前端界面与交互 =================
st.title("🚀 每日简报自动生成系统")
st.markdown("请在下方上传相应的文件并填入数据，点击生成即可下载报表。")

with st.expander("📁 第一步：上传 Excel 文件", expanded=True):
    col1, col2, col3 = st.columns(3)
    with col1:
        template_file = st.file_uploader("1. 上传【模板.xlsx】", type=['xlsx'])
    with col2:
        raw_data_file = st.file_uploader("2. 上传【导出数据.xlsx】", type=['xlsx'])
    with col3:
        weighing_file = st.file_uploader("3. 上传【称重数据.xlsx】", type=['xlsx'])

with st.expander("📝 第二步：粘贴文本数据", expanded=True):
    baiyun_text = st.text_area("粘贴【白云建废】文字内容：", height=150)
    huanfu_text = st.text_area("粘贴【环服公司接收污水】文字内容：", height=150)

with st.expander("🖼️ 第三步：填写增城建废净重（无数据则留0）", expanded=True):
    col_a, col_b, col_c = st.columns(3)
    z_zx = col_a.number_input("装修垃圾", value=0.0, step=0.1)
    z_zz = col_b.number_input("砖渣", value=0.0, step=0.1)
    z_hnt = col_c.number_input("混凝土块", value=0.0, step=0.1)
    col_d, col_e, _ = st.columns(3)
    z_jp = col_d.number_input("级配碎石", value=0.0, step=0.1)
    z_sn = col_e.number_input("水泥稳定碎石", value=0.0, step=0.1)

# ================= 触发执行 =================
if st.button("✨ 开始分析并生成报表", use_container_width=True, type="primary"):
    if not (template_file and raw_data_file and weighing_file):
        st.warning("⚠️ 请先上传三个必要的 Excel 文件！")
    else:
        with st.spinner("⏳ 正在全力分析计算数据，请稍候..."):
            try:
                # 1. 处理数据
                tot_sewage, to_hf, to_pwr = process_weighing_data(weighing_file)

                by_shizha = extract_float(r'石渣）?[^\d]*([\d.]+)', baiyun_text)
                by_shuinitou = extract_float(r'水泥头）?[^\d]*([\d.]+)', baiyun_text)
                by_yuanshengshi = extract_float(r'原生石）?[^\d]*([\d.]+)', baiyun_text)
                by_jianfei_total = by_shizha + by_shuinitou + by_yuanshengshi

                by_hunningtu = extract_float(r'原生混凝土[^\d]*([\d.]+)', baiyun_text)
                by_zaisheng12 = extract_float(r'再生1-2石[^\d]*([\d.]+)', baiyun_text)
                by_zaishengshuiwen = extract_float(r'再生水稳[^\d]*([\d.]+)', baiyun_text)

                hf_data = {
                    '总量': extract_float(r'进场总量[^\d]*([\d.]+)', huanfu_text),
                    '白云区': extract_float(r'白云区[^\d]*([\d.]+)', huanfu_text),
                    '人和镇': extract_float(r'人和镇[^\d]*([\d.]+)', huanfu_text),
                    '太和镇': extract_float(r'太和镇[^\d]*([\d.]+)', huanfu_text),
                    '云埔街道': extract_float(r'云埔街道[^\d]*([\d.]+)', huanfu_text),
                    '九龙镇': extract_float(r'九龙镇[^\d]*([\d.]+)', huanfu_text),
                    '天河城管': extract_float(r'天河城管局[^\d]*([\d.]+)', huanfu_text),
                }

                # 自查逻辑显示在网页上
                calc_hf_sum = to_hf + hf_data['白云区'] + hf_data['人和镇'] + hf_data['太和镇'] + \
                              hf_data['云埔街道'] + hf_data['九龙镇'] + hf_data['天河城管']

                if abs(calc_hf_sum - hf_data['总量']) < 0.01:
                    st.success("✅ 校验通知：环服公司接收污水数量相加核对无误")
                else:
                    st.error(
                        f"⚠️ 校验警告：环服公司接收污水数量错误 (各项相加={round(calc_hf_sum, 2)}, 但文本总量={hf_data['总量']})")

                # 2. 强力注入 Excel
                tmpl_wb = openpyxl.load_workbook(template_file)
                tmpl_sheet = tmpl_wb.active
                raw_wb = openpyxl.load_workbook(raw_data_file)
                raw_sheet = raw_wb.active

                yesterday = datetime.now() - timedelta(days=1)
                report_date_str = yesterday.strftime("%Y%m%d")

                for r in range(1, 4):
                    for c in range(1, 5):
                        val = str(raw_sheet.cell(r, c).value)
                        if "生产运营情况" in val:
                            match = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', val)
                            if match: report_date_str = f"{match.group(1)}{int(match.group(2)):02d}{int(match.group(3)):02d}"
                            break

                output_file_name = f"安全生产每日简报_{report_date_str}.xlsx"

                copy_system_data_sequential(raw_sheet, tmpl_sheet)

                r_zc = get_row_by_keywords(tmpl_sheet, ["增城建废", "增城"], 50)
                r_by = get_row_by_keywords(tmpl_sheet, ["白云建废", "白云"], r_zc + 10)
                r_sewage = get_row_by_keywords(tmpl_sheet, ["检查专项", "垃圾转运站污水", "污水转运"], r_by + 10)

                inject_manual_data(tmpl_sheet, ["装修垃圾"], z_zx, r_zc, r_by)
                inject_manual_data(tmpl_sheet, ["砖渣"], z_zz, r_zc, r_by)
                inject_manual_data(tmpl_sheet, ["混凝土"], z_hnt, r_zc, r_by)
                inject_manual_data(tmpl_sheet, ["再生水稳"], z_jp + z_sn, r_zc, r_by)

                inject_manual_data(tmpl_sheet, ["建筑废弃物进厂", "建废"], by_jianfei_total, r_by, r_sewage)
                inject_manual_data(tmpl_sheet, ["混凝土出厂量", "原生混凝土", "混凝土出厂"], by_hunningtu, r_by,
                                   r_sewage)
                inject_manual_data(tmpl_sheet, ["再生骨料1-2石", "再生1-2石", "再生骨料"], by_zaisheng12, r_by,
                                   r_sewage)
                inject_manual_data(tmpl_sheet, ["再生水稳"], by_zaishengshuiwen, r_by, r_sewage)

                fix_bottom_paragraphs(raw_sheet, tmpl_sheet, tot_sewage, to_hf, to_pwr, hf_data)

                # 3. 将生成的 Excel 写入内存缓存，提供给用户下载
                output_buffer = io.BytesIO()
                tmpl_wb.save(output_buffer)
                output_buffer.seek(0)

                st.balloons()  # 放个庆祝气球动画
                st.success(f"🎉 报表生成成功！({output_file_name})")

                # 下载按钮
                st.download_button(
                    label="⬇️ 点击下载生成的成品 Excel",
                    data=output_buffer,
                    file_name=output_file_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary"
                )

            except Exception as e:
                st.error(f"发生致命错误，请检查上传文件格式是否正确：{e}")
