import streamlit as st
import pandas as pd
import re
import io
import warnings

warnings.filterwarnings('ignore')

# ================= 配置 =================
st.set_page_config(page_title="电商库存计算系统", page_icon="📦", layout="wide")
st.title("📦 电商套件库存自动计算系统 (ICAS)")
st.markdown("---")

# ================= 侧边栏：配置与上传 =================
with st.sidebar:
    st.header("1. 参数设置")
    online_ratio = st.slider("线上库存比例 (安全系数)", 0.1, 1.0, 0.3, 0.1)
    st.info(f"当前设置：算出理论库存后，只上架 **{int(online_ratio*100)}%**")
    
    st.header("2. 文件上传")
    file_stock = st.file_uploader("上传 stock.xlsx (物理库存)", type=['xlsx'])
    file_ratio = st.file_uploader("上传 ratio.xlsx (销售比例)", type=['xlsx'])
    file_map = st.file_uploader("上传 mapping.xlsx (SKU映射)", type=['xlsx'])
    file_online = st.file_uploader("上传 online.xlsx (线上数据)", type=['xlsx'])

# ================= 核心逻辑函数 (复用之前的逻辑) =================
# ... (此处省略了重复的常量定义，直接使用之前的逻辑) ...
COLOR_MAP = {
    '木青绿': {'full_name': '木青绿（四季款）', 'style': '四季款'},
    '米白': {'full_name': '米白（四季款）', 'style': '四季款'},
    '丁香紫': {'full_name': '丁香紫（四季款）', 'style': '四季款'},
    '雨雾蓝': {'full_name': '雨雾蓝（四季款）', 'style': '四季款'},
    '羊绒棕': {'full_name': '羊绒棕（四季款）', 'style': '四季款'},
    '暮云粉': {'full_name': '暮云粉（四季款）', 'style': '四季款'},
    '繁星黄': {'full_name': '繁星黄（加暖款）', 'style': '加暖款'},
    '暮光褐': {'full_name': '暮光褐（加暖款）', 'style': '加暖款'},
    '松烟灰': {'full_name': '松烟灰（四季款）', 'style': '四季款'}
}

SKU_RULES = [
    {'name': '1.5米床单款(配200)', 'sheet_type': '床单', 'sheet_spec': '240*250', 'duvet_spec': '200*230'},
    {'name': '1.5米床笠款(配200)', 'sheet_type': '床笠', 'sheet_spec': '150*200', 'duvet_spec': '200*230'},
    {'name': '1.5米床单款(配220)', 'sheet_type': '床单', 'sheet_spec': '240*250', 'duvet_spec': '220*240'},
    {'name': '1.5米床笠款(配220)', 'sheet_type': '床笠', 'sheet_spec': '150*200', 'duvet_spec': '220*240'},
    {'name': '1.8米床单款(配200)', 'sheet_type': '床单', 'sheet_spec': '250*270', 'duvet_spec': '200*230'},
    {'name': '1.8米床笠款(配200)', 'sheet_type': '床笠', 'sheet_spec': '180*200', 'duvet_spec': '200*230'},
    {'name': '1.8米床单款(配220)', 'sheet_type': '床单', 'sheet_spec': '250*270', 'duvet_spec': '220*240'},
    {'name': '1.8米床笠款(配220)', 'sheet_type': '床笠', 'sheet_spec': '180*200', 'duvet_spec': '220*240'},
    {'name': '2.0米床单款', 'sheet_type': '床单', 'sheet_spec': '250*270', 'duvet_spec': '220*240'},
    {'name': '2.0米床笠款', 'sheet_type': '床笠', 'sheet_spec': '200*200', 'duvet_spec': '220*240'},
    {'name': '2.2米床笠款', 'sheet_type': '床笠', 'sheet_spec': '220*200', 'duvet_spec': '220*240'},
]

def match_target_color(spec_str):
    if not isinstance(spec_str, str): return "未知"
    for c_name, info in COLOR_MAP.items():
        if c_name in spec_str:
            target_style = info['style']
            if target_style == '四季款' and '四季' in spec_str: return info['full_name']
            elif target_style == '加暖款' and '加暖' in spec_str: return info['full_name']
    return "未知"

def strict_parse_spec(row):
    name = str(row['商品名称'])
    spec = str(row['颜色及规格'])
    nums = re.findall(r'\d+', spec)
    nums = [int(n) for n in nums]
    if '枕套' in name: return '枕套', '通用'
    dims = sorted([n for n in nums if n > 50])
    if len(dims) >= 2:
        d1, d2 = dims[-2], dims[-1]
        if 195 <= d1 <= 205 and 215 <= d2 <= 225:
            if '床笠' in name or '床笠' in spec: return '床笠', '220*200'
        if 195 <= d1 <= 205 and 195 <= d2 <= 205:
            if '床笠' in name or '床笠' in spec: return '床笠', '200*200'
        if 175 <= d1 <= 185 and 195 <= d2 <= 205:
            if '床笠' in name or '床笠' in spec: return '床笠', '180*200'
            if '床单' in name or '床单' in spec: return '床单', '180*230'
        if 145 <= d1 <= 155 and 195 <= d2 <= 205:
            if '床笠' in name or '床笠' in spec: return '床笠', '150*200'
            if '被套' in name: return '被套', '150*200'
        spec_str = f"{d1}*{d2}"
        if spec_str == "200*230": return '被套', '200*230'
        if spec_str == "220*240": return '被套', '220*240'
        if spec_str == "240*250": return '床单', '240*250'
        if spec_str == "250*270": return '床单', '250*270'
    return '未知', '未知'

def map_name_to_sku(raw_name):
    n = str(raw_name)
    if '2.2米' in n and '床笠' in n: return '2.2米床笠款'
    if '2.0米' in n or '2米' in n:
        if '床单' in n: return '2.0米床单款'
        if '床笠' in n: return '2.0米床笠款'
    if '1.8米' in n:
        if '床单' in n:
            if '200' in n: return '1.8米床单款(配200)'
            if '220' in n: return '1.8米床单款(配220)'
        if '床笠' in n:
            if '200' in n: return '1.8米床笠款(配200)'
            if '220' in n: return '1.8米床笠款(配220)'
    if '1.5米' in n:
        if '床单' in n:
            if '200' in n: return '1.5米床单款(配200)'
            if '220' in n: return '1.5米床单款(配220)'
        if '床笠' in n:
            if '200' in n: return '1.5米床笠款(配200)'
            if '220' in n: return '1.5米床笠款(配200)'
    return "未知"

def normalize_map_color(raw_color):
    c = str(raw_color).strip()
    for k in COLOR_MAP.keys():
        if k in c:
            info = COLOR_MAP[k]
            if '四季' in c and info['style'] == '四季款': return info['full_name']
            if '加暖' in c and info['style'] == '加暖款': return info['full_name']
            return info['full_name']
    return "未知"

def clean_id(val):
    if pd.isna(val): return ""
    s = str(val).strip()
    if s.endswith('.0'): return s[:-2]
    return s

# ================= 主界面逻辑 =================

if st.button("🚀 开始计算并生成表格", type="primary"):
    if not all([file_stock, file_ratio, file_map, file_online]):
        st.error("❌ 请先在左侧上传所有 4 个必要文件！")
    else:
        try:
            with st.spinner('正在处理数据...'):
                # 1. 读取数据
                df_stock = pd.read_excel(file_stock)
                df_ratios = pd.read_excel(file_ratio, header=None)
                df_map = pd.read_excel(file_map, header=None)
                df_online = pd.read_excel(file_online)

                # 2. 计算逻辑 (inventory_calc)
                df_stock['解析颜色Key'] = df_stock['颜色及规格'].apply(match_target_color)
                df_stock['解析类型'], df_stock['解析规格'] = zip(*df_stock.apply(strict_parse_spec, axis=1))
                df_valid = df_stock[(df_stock['解析颜色Key'] != '未知') & (df_stock['解析类型'] != '未知')]
                df_valid['可用数'] = pd.to_numeric(df_valid['可用数'], errors='coerce').fillna(0)
                df_agg = df_valid.groupby(['解析颜色Key', '解析类型', '解析规格'])['可用数'].sum().reset_index()
                inventory_dict = dict(zip(df_agg['解析颜色Key'] + '_' + df_agg['解析类型'] + '_' + df_agg['解析规格'], df_agg['可用数']))

                sku_ratio_map = {}
                for index, row in df_ratios.iterrows():
                    name = str(row[0]).strip()
                    try:
                        ratio = float(row[1]) if isinstance(row[1], (int, float)) else float(row[1].strip().replace('%', '')) / 100
                    except: ratio = 0
                    key = map_name_to_sku(name)
                    if key != "未知": sku_ratio_map[key] = ratio

                calc_results = {}
                unique_colors = df_agg['解析颜色Key'].unique()

                for color in unique_colors:
                    current_skus = []
                    for rule in SKU_RULES:
                        sku_name = rule['name']
                        base_ratio = sku_ratio_map.get(sku_name, 0)
                        key_sheet = f"{color}_{rule['sheet_type']}_{rule['sheet_spec']}"
                        key_duvet = f"{color}_被套_{rule['duvet_spec']}"
                        pillow_stock = df_agg[(df_agg['解析颜色Key'] == color) & (df_agg['解析类型'] == '枕套')]['可用数'].sum()
                        sheet_stock = inventory_dict.get(key_sheet, 0)
                        duvet_stock = inventory_dict.get(key_duvet, 0)
                        
                        current_skus.append({
                            'rule': rule, 'ratio': base_ratio,
                            'stock_sheet': sheet_stock, 'stock_duvet': duvet_stock, 'stock_pillow': pillow_stock,
                            'key_sheet': key_sheet, 'key_duvet': key_duvet
                        })
                    
                    duvet_groups = {}
                    sheet_groups = {}
                    for item in current_skus:
                        duvet_groups[item['key_duvet']] = duvet_groups.get(item['key_duvet'], 0) + item['ratio']
                        sheet_groups[item['key_sheet']] = sheet_groups.get(item['key_sheet'], 0) + item['ratio']
                    total_ratio = sum(item['ratio'] for item in current_skus) or 1
                    
                    for item in current_skus:
                        d_total = duvet_groups.get(item['key_duvet'], 0)
                        w_duvet = item['ratio'] / d_total if d_total > 0 else 0
                        allocated_duvet = item['stock_duvet'] * w_duvet
                        
                        s_total = sheet_groups.get(item['key_sheet'], 0)
                        w_sheet = item['ratio'] / s_total if s_total > 0 else 0
                        allocated_sheet = item['stock_sheet'] * w_sheet
                        
                        w_pillow = item['ratio'] / total_ratio
                        allocated_pillow = item['stock_pillow'] * w_pillow
                        
                        limits = {'被套': allocated_duvet, '床单/笠': allocated_sheet, '枕套': allocated_pillow}
                        theoretical_stock = int(min(limits.values()))
                        final_stock = int(theoretical_stock * online_ratio)
                        
                        calc_results[(color, item['rule']['name'])] = {
                            'final': final_stock, 'theoretical': theoretical_stock, 'bottleneck': min(limits, key=limits.get),
                            'alloc_duvet': round(allocated_duvet, 1), 'alloc_sheet': round(allocated_sheet, 1), 'alloc_pillow': round(allocated_pillow, 1),
                            'raw_duvet': item['stock_duvet'], 'raw_sheet': item['stock_sheet'], 'raw_pillow': item['stock_pillow']
                        }

                df_map = df_map.iloc[1:]
                df_map.columns = ['skuID', 'raw_name', 'raw_color']
                output_data = []
                for idx, row in df_map.iterrows():
                    sku_id = str(row['skuID']).strip().replace('.0', '')
                    target_name = map_name_to_sku(row['raw_name'])
                    target_color = normalize_map_color(row['raw_color'])
                    res = calc_results.get((target_color, target_name), {'final': 0, 'theoretical': 0, 'bottleneck': '无数据', 'alloc_duvet':0, 'alloc_sheet':0, 'alloc_pillow':0, 'raw_duvet':0, 'raw_sheet':0, 'raw_pillow':0})
                    
                    output_data.append({
                        'SKU ID': sku_id, '原始名称': row['raw_name'], '原始颜色': row['raw_color'], '解析SKU': target_name,
                        '最终可售库存': res['final'], '---': '---', '短板组件': res['bottleneck'], '理论可组数': res['theoretical'],
                        '分配_被套': res['alloc_duvet'], '分配_床单/笠': res['alloc_sheet'], '分配_枕套': res['alloc_pillow'],
                        '物理库存_被套': res['raw_duvet'], '物理库存_床单/笠': res['raw_sheet'], '物理库存_枕套': res['raw_pillow']
                    })
                df_result = pd.DataFrame(output_data)

                # 3. 生成上传表逻辑 (generate_upload)
                df_result['SKU ID'] = df_result['SKU ID'].apply(clean_id)
                online_sku_col = 'skuId' if 'skuId' in df_online.columns else 'sku编码'
                online_prod_col = '商品Id' if '商品Id' in df_online.columns else '商品ID'
                online_stock_col = '可售库存'
                df_online[online_sku_col] = df_online[online_sku_col].apply(clean_id)
                
                merged = pd.merge(df_result, df_online[[online_sku_col, online_prod_col, online_stock_col]], left_on='SKU ID', right_on=online_sku_col, how='left')
                
                upload_rows = []
                skipped_count = 0
                for index, row in merged.iterrows():
                    sku_id = row['SKU ID']
                    prod_id = row[online_prod_col]
                    target_stock = int(row['最终可售库存'])
                    current_stock = int(row[online_stock_col]) if pd.notna(row[online_stock_col]) else 0
                    if pd.isna(prod_id) or prod_id == "": continue
                    diff = target_stock - current_stock
                    
                    if diff > 0:
                        upload_rows.append({
                            '商品ID（必填）': prod_id, 'skuID（商品无sku则不填）': sku_id,
                            '仓库编码（无仓则不填）': "", '仓库类型（无仓则不填，有仓则填 门店 或 仓库）': "",
                            '库存修改方向（必填，填 增加 或者 减少）': "增加", '库存变更数量（必填）': diff
                        })
                    elif diff < 0:
                        skipped_count += 1
                
                df_upload = pd.DataFrame(upload_rows)
                if not upload_rows:
                    st.warning(f"⚠️ 没有需要增加库存的商品 (已忽略 {skipped_count} 条减少记录)")
                    df_upload = pd.DataFrame() # 空表
                else:
                    st.success(f"✅ 成功生成！新增 {len(df_upload)} 条记录，忽略 {skipped_count} 条减少记录。")

                # 4. 提供下载
                col1, col2 = st.columns(2)
                
                # 导出结果表
                buffer_result = io.BytesIO()
                df_result.to_excel(buffer_result, index=False)
                col1.download_button("📥 下载计算明细 (result.xlsx)", data=buffer_result, file_name="result.xlsx")
                
                # 导出上传表
                if not df_upload.empty:
                    buffer_upload = io.BytesIO()
                    df_upload.to_excel(buffer_upload, index=False)
                    col2.download_button("📤 下载平台导入表 (大促版)", data=buffer_upload, file_name="库存导入表_大促上传版.xlsx")

        except Exception as e:
            st.error(f"发生错误: {e}")
            st.exception(e)

st.markdown("---")
st.caption("Designed for Internal Use Only | v3.0 Web Version")
