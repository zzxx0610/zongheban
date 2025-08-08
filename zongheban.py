import streamlit as st
import pandas as pd
import os
import io
import zipfile
import time
import datetime

# --- 页面基础设置 ---
st.set_page_config(
    page_title="德康数据处理工具集",
    page_icon="🚀",
    layout="wide"
)

# ==============================================================================
# 工具一：数据转换与拆分
# ==============================================================================

# --- 工具一：目标表格的字段列表 ---
TARGET_COLUMNS_TOOL1 = [
    '装货单编号', '卸货单编号', '司机', '手机号', '车牌号', '挂车', 
    '装车量(吨)', '卸货量(吨)', '装车时间', '卸货时间', '司机运费单价', 
    '发货单位名称', '发货单位证件号', '发货点简称', '发货(省)', '发货(市)', 
    '发货(区)', '发货详细地址', '发货联系人', '发货联系人电话', 
    '收货单位名称', '收货单位证件号', '收获地址简称', '收货(省)', '收货(市)', 
    '收货(区)', '收货详细地址', '收货联系人', '收货联系人电话'
]

# ... (文件顶部的 import 和常量定义保持不变) ...

def transform_and_process_tool1(uploaded_file, group_by_column, shipper_info, log_container):
    """工具一核心函数：读取、转换（加入发货方信息）、拆分并打包。"""
    logs = []
    def log_message(message):
        logs.append(message)
        log_container.markdown("```\n" + "\n".join(logs) + "\n```")

    try:
        source_filename = os.path.splitext(uploaded_file.name)[0]
        log_message(f"准备处理文件: {uploaded_file.name}")
        df_source = pd.read_excel(uploaded_file)
        total_rows = len(df_source)
        log_message(f"✅ 成功读取源文件，共包含 {total_rows} 条数据。")
        log_message("⏳ 开始进行数据结构转换...")
        
        # 1. 先创建一个空的DataFrame，列名为目标列
        df_target = pd.DataFrame(columns=TARGET_COLUMNS_TOOL1)

        # 2. 填充从源表映射的列
        df_target['司机'] = df_source['司机姓名（收款人）']
        df_target['手机号'] = df_source['司机手机号码（收款人）']
        df_target['车牌号'] = df_source['车牌']
        
        # 处理时间列
        df_target['装车时间'] = pd.to_datetime(df_source['装车时间'], errors='coerce').dt.strftime('%Y/%m/%d %H:%M')
        df_target['卸货时间'] = pd.to_datetime(df_source['卸货时间'], errors='coerce').dt.strftime('%Y/%m/%d %H:%M')

        # 映射货主名称
        df_target['收货单位名称'] = df_source['货主名称']
        df_target['收获地址简称'] = df_source['货主名称']
        df_target['收货联系人'] = df_source['货主名称']

        # 映射数量
        df_target['装车量(吨)'] = df_source['司机装货数量']
        df_target['卸货量(吨)'] = df_source['司机装货数量']
        
        # 计算运费单价
        里程 = pd.to_numeric(df_source['里程'], errors='coerce')
        单价 = pd.to_numeric(df_source['司机运输单价（人民币）'], errors='coerce')
        df_target['司机运费单价'] = (里程 * 单价).where(里程.notna() & 单价.notna(), None)
        
        # 将用于分组的“区域”列也加入，后面会用到
        df_target[group_by_column] = df_source[group_by_column]

        # 3. 批量填充用户输入的发货方信息
        for key, value in shipper_info.items():
            # 如果用户输入为空字符串，我们将其视为None，这样在Excel中会是空白单元格
            actual_value = value if value else None
            df_target[key] = actual_value

        log_message("✅ 数据结构转换完成！")
        log_message("-" * 40)
        
        unique_groups = df_source[group_by_column].dropna().unique()
        log_message(f"🔍 在“{group_by_column}”列中发现 {len(unique_groups)} 个独立的项目，准备开始拆分...")
        
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            for i, group_value in enumerate(unique_groups, 1):
                # 从转换后的df_target中筛选数据
                target_group_df = df_target[df_target[group_by_column] == group_value]
                
                # 移除辅助的分组列，并确保最终列顺序正确
                final_df_to_save = target_group_df.reindex(columns=TARGET_COLUMNS_TOOL1)

                safe_filename = "".join([c for c in str(group_value) if c.isalnum() or c in (' ', '_', '-')]).rstrip() or f"未命名区域_{i}"
                
                excel_buffer = io.BytesIO()
                final_df_to_save.to_excel(excel_buffer, index=False, engine='openpyxl')
                excel_buffer.seek(0)
                zf.writestr(f"{safe_filename}.xlsx", excel_buffer.read())
                
                log_message(f"({i}/{len(unique_groups)}) 已生成文件: {safe_filename}.xlsx (行数: {len(final_df_to_save)})")
                time.sleep(0.01)

        log_message("-" * 40); log_message("✅ 所有表格拆分完成！")
        zip_buffer.seek(0)
        return zip_buffer, source_filename

    except Exception as e:
        # 提供更详细的错误信息，比如是哪一列出了问题
        if isinstance(e, KeyError):
            st.error(f"处理失败: 源文件中缺少名为 '{e.args[0]}' 的列。请检查上传的文件。")
            log_message(f"❌ 错误详情: 源文件中缺少列 '{e.args[0]}'")
        else:
            st.error(f"处理失败: {e}")
            log_message(f"❌ 错误详情: {e}")
        return None, None

def run_tool1():
    st.header("✨ 工具一：数据转换与按区域拆分")
    st.markdown("上传源表，输入发货方信息，工具将按 **“区域”** 字段拆分数据并生成多个Excel文件。")
    
    st.subheader("步骤 1: 输入发货方信息")
    shipper_info = {}
    col1, col2, col3 = st.columns(3)
    with col1:
        shipper_info['发货单位名称'] = st.text_input("发货单位名称", key="t1_shipper_name")
        shipper_info['发货单位证件号'] = st.text_input("发货单位证件号", value="", key="t1_shipper_id") # 默认为空字符串
        shipper_info['发货点简称'] = st.text_input("发货点简称", key="t1_shipper_shortname")
    with col2:
        shipper_info['发货(省)'] = st.text_input("发货(省)", key="t1_shipper_prov")
        shipper_info['发货(市)'] = st.text_input("发货(市)", key="t1_shipper_city")
        shipper_info['发货(区)'] = st.text_input("发货(区)", key="t1_shipper_dist")
    with col3:
        shipper_info['发货详细地址'] = st.text_input("发货详细地址", key="t1_shipper_addr")
        shipper_info['发货联系人'] = st.text_input("发货联系人", key="t1_shipper_contact")
        shipper_info['发货联系人电话'] = st.text_input("发货联系人电话", key="t1_shipper_phone")

    st.subheader("步骤 2: 上传源数据文件")
    uploaded_file = st.file_uploader("上传您的源数据 Excel 表", type=['xlsx'], key="tool1_uploader")
    
    if uploaded_file:
        st.subheader("步骤 3: 开始处理")
        log_container = st.empty()
        log_container.info("准备就绪...")
        if st.button("🚀 开始转换并拆分", use_container_width=True, key="tool1_button"):
            log_container.empty()
            if not shipper_info['发货单位名称']:
                st.warning("请至少填写“发货单位名称”。")
            else:
                with st.spinner("正在处理中，请稍候..."):
                    zip_buffer, source_filename = transform_and_process_tool1(uploaded_file, "区域", shipper_info, log_container)
                if zip_buffer:
                    st.success("处理完成！")
                    st.download_button(
                        "📥 下载拆分结果 (ZIP)", zip_buffer, f'{source_filename}_按区域拆分.zip',
                        'application/zip', use_container_width=True
                    )

# ==============================================================================
# 工具二：收货人信息库管理
# ==============================================================================
CONTACT_COLUMNS_TOOL2 = [
    '收货单位名称', '收货单位证件号', '收获地址简称', '收货(省)', '收货(市)', 
    '收货(区)', '收货详细地址', '收货联系人', '收货联系人电话'
]

def merge_and_update_contacts_tool2(df_master, df_new_data):
    # ... (此函数逻辑保持不变)
    df_updates = df_new_data[df_new_data.columns.intersection(CONTACT_COLUMNS_TOOL2)].copy()
    df_updates.dropna(subset=['收货单位名称'], inplace=True)
    if df_updates.empty: return df_master, 0, 0
    df_updates.drop_duplicates(subset=['收货单位名称'], keep='last', inplace=True)

    if df_master is None or df_master.empty:
        df_final = pd.DataFrame(columns=CONTACT_COLUMNS_TOOL2).merge(df_updates, how='outer')
        return df_final.sort_values(by='收货单位名称').reset_index(drop=True), len(df_updates), 0

    df_master.set_index('收货单位名称', inplace=True); df_updates.set_index('收货单位名称', inplace=True)
    new_contacts = df_updates[~df_updates.index.isin(df_master.index)]
    common_contacts_count = df_updates.index.isin(df_master.index).sum()
    df_master.update(df_updates)
    df_final = pd.concat([df_master, new_contacts]).reset_index()
    return df_final.reindex(columns=CONTACT_COLUMNS_TOOL2).sort_values(by='收货单位名称').reset_index(drop=True), len(new_contacts), common_contacts_count

def run_tool2():
    st.header("📇 工具二：收货人信息库管理")
    st.markdown("上传主信息库和新数据文件，工具会自动合并、更新收货人信息。")
    col1, col2 = st.columns(2)
    with col1:
        master_file = st.file_uploader("上传主信息库 (可选)", type=['xlsx'], key="tool2_master")
    with col2:
        new_data_file = st.file_uploader("上传新数据文件 (必需)", type=['xlsx'], key="tool2_new")

    if new_data_file:
        # ... (处理和下载逻辑与之前独立版本相同)
        if st.button("🚀 开始合并/更新", use_container_width=True, key="tool2_button"):
            df_master = pd.read_excel(master_file) if master_file else None
            df_new_data = pd.read_excel(new_data_file)
            updated_df, added, updated = merge_and_update_contacts_tool2(df_master, df_new_data)
            if updated_df is not None:
                st.success("处理完成！")
                st.info(f"新增 **{added}** 条，更新 **{updated}** 条。")
                st.dataframe(updated_df)
                output_buffer = io.BytesIO()
                updated_df.to_excel(output_buffer, index=False)
                download_filename = f"{os.path.splitext(new_data_file.name)[0]}-收货人.xlsx"
                st.download_button("📥 下载更新后的主信息库", output_buffer, download_filename, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True)


# ==============================================================================
# 工具三：表格信息完善
# ==============================================================================
def enrich_data_table_tool3(df_regional, df_contacts):
    # ... (此函数逻辑保持不变)
    if df_contacts.empty or '收货单位名称' not in df_contacts.columns: return None, 0
    df_contacts.set_index('收货单位名称', inplace=True)
    enriched_count = 0
    for col in CONTACT_COLUMNS_TOOL2:
        if col in df_regional.columns and col in df_contacts.columns:
            fill_values = df_regional['收货单位名称'].map(df_contacts[col])
            # 统计实际填充了多少
            enriched_mask = df_regional[col].isna() & fill_values.notna()
            enriched_count = max(enriched_count, enriched_mask.sum())
            df_regional[col] = df_regional[col].fillna(fill_values)
    return df_regional, enriched_count

def run_tool3():
    st.header("✍️ 工具三：表格信息完善")
    st.markdown("上传待完善的区域表和收货人信息库，工具将自动填充地址、电话等信息。")
    col1, col2 = st.columns(2)
    with col1:
        regional_file = st.file_uploader("上传待完善的区域表", type=['xlsx'], key="tool3_regional")
    with col2:
        contacts_file = st.file_uploader("上传收货人信息库", type=['xlsx'], key="tool3_contacts")

    if regional_file and contacts_file:
        # ... (处理和下载逻辑与之前独立版本相同)
        if st.button("🚀 开始完善表格", use_container_width=True, key="tool3_button"):
            df_regional = pd.read_excel(regional_file)
            df_contacts = pd.read_excel(contacts_file)
            enriched_df, count = enrich_data_table_tool3(df_regional.copy(), df_contacts)
            if enriched_df is not None:
                st.success("表格完善成功！")
                st.info(f"成功匹配并填充了 **{count}** 条记录。")
                st.dataframe(enriched_df)
                output_buffer = io.BytesIO()
                enriched_df.to_excel(output_buffer, index=False)
                download_filename = f"{os.path.splitext(regional_file.name)[0]}_已完善.xlsx"
                st.download_button("📥 下载完善后的表格", output_buffer, download_filename, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True)

# ==============================================================================
# 主应用导航
# ==============================================================================
st.sidebar.title("🛠️ 导航")
app_mode = st.sidebar.selectbox(
    "请选择要使用的工具",
    [
        "工具一：数据转换与按区域拆分",
        "工具二：收货人信息库管理",
        "工具三：表格信息完善"
    ]
)

st.title("德康数据处理工具集")
st.markdown("---")

if app_mode == "工具一：数据转换与按区域拆分":
    run_tool1()
elif app_mode == "工具二：收货人信息库管理":
    run_tool2()
elif app_mode == "工具三：表格信息完善":
    run_tool3()
