import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import os
from datetime import datetime
import numpy as np
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

# 页面配置
st.set_page_config(
    page_title="市场数据分析工具",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# 自定义CSS样式
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .metric-card {
        background-color: #f8f9fa;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #1f77b4;
    }
    .upload-section {
        background-color: #e8f4fd;
        padding: 1.5rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
    }
</style>
""", unsafe_allow_html=True)

# 初始化session state
if 'uploaded_files' not in st.session_state:
    st.session_state.uploaded_files = {}
if 'cleaned_data' not in st.session_state:
    st.session_state.cleaned_data = {}

def load_excel_data(uploaded_file, time_period, platform):
    """加载Excel文件数据"""
    try:
        df = pd.read_excel(uploaded_file)
        
        # 检查必要的列是否存在（成交均价将自动计算，不需要在Excel中提供）
        required_columns = ['商品名称', '商品链接', '零售额', '零售量', '品牌']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            st.error(f"Excel文件缺少必要的列: {', '.join(missing_columns)}")
            return None
        
        # 添加时间和平台信息
        df['时间段'] = time_period
        df['平台'] = platform
        
        # 数据清洗：处理数值列
        df['零售额'] = pd.to_numeric(df['零售额'], errors='coerce')
        df['零售量'] = pd.to_numeric(df['零售量'], errors='coerce')
        
        # 删除无效数据（零售额和零售量不能为空或0）
        df = df.dropna(subset=['零售额', '零售量'])
        df = df[(df['零售额'] > 0) & (df['零售量'] > 0)]
        
        # 计算成交均价：零售额 ÷ 零售量
        df['成交均价'] = df['零售额'] / df['零售量']
        
        return df
    except Exception as e:
        st.error(f"读取Excel文件时出错: {str(e)}")
        return None

def clean_data_by_keywords(df, keywords):
    """根据关键词清洗数据"""
    if not keywords:
        return df
    
    # 将关键词转换为小写，并分割多个关键词
    keyword_list = [kw.strip().lower() for kw in keywords.split(',') if kw.strip()]
    
    # 过滤掉包含关键词的商品
    mask = ~df['商品名称'].str.lower().str.contains('|'.join(keyword_list), na=False)
    cleaned_df = df[mask].copy()
    
    return cleaned_df

def calculate_market_overview(data_dict):
    """计算整体市场概览"""
    if not data_dict:
        return None
    
    overview_data = []
    
    for key, df in data_dict.items():
        # 从键中提取时间段和平台信息
        time_period, platform = key.split('_')
        
        total_revenue = df['零售额'].sum()
        total_quantity = df['零售量'].sum()
        # 平均成交价 = 总销售额 ÷ 总销售量
        avg_price = total_revenue / total_quantity if total_quantity > 0 else 0
        
        overview_data.append({
            '时间段': time_period,
            '平台': platform,
            '零售额': total_revenue,
            '零售量': total_quantity,
            '成交均价': avg_price
        })
    
    # 添加所有平台合并的数据
    for time_period in set([key.split('_')[0] for key in data_dict.keys()]):
        # 合并该时间段所有平台的数据
        time_data = []
        for key, df in data_dict.items():
            if key.startswith(f"{time_period}_"):
                time_data.append(df)
        
        if time_data:
            combined_df = pd.concat(time_data, ignore_index=True)
            total_revenue_combined = combined_df['零售额'].sum()
            total_quantity_combined = combined_df['零售量'].sum()
            avg_price_combined = total_revenue_combined / total_quantity_combined if total_quantity_combined > 0 else 0
            
            overview_data.append({
                '时间段': time_period,
                '平台': '所有平台',
                '零售额': total_revenue_combined,
                '零售量': total_quantity_combined,
                '成交均价': avg_price_combined
            })
    
    return pd.DataFrame(overview_data)

def calculate_price_segment_analysis(data_dict, price_ranges):
    """计算价位段分析"""
    if not data_dict:
        return None
    
    segment_data = []
    
    for key, df in data_dict.items():
        # 从键中提取时间段和平台信息
        time_period, platform = key.split('_')
        
        # 计算该时间段该平台的总零售额和零售量（用于占比计算）
        total_revenue = df['零售额'].sum()
        total_quantity = df['零售量'].sum()
        
        for i, (min_price, max_price) in enumerate(price_ranges):
            if max_price == 999999:
                mask = df['成交均价'] >= min_price
                segment_name = f"{min_price}+"
            else:
                mask = (df['成交均价'] >= min_price) & (df['成交均价'] < max_price)
                segment_name = f"{min_price}-{max_price}"
            
            segment_df = df[mask]
            
            if len(segment_df) > 0:
                revenue = segment_df['零售额'].sum()
                quantity = segment_df['零售量'].sum()
                
                segment_data.append({
                    '时间段': time_period,
                    '平台': platform,
                    '价位段': segment_name,
                    '零售额': revenue,
                    '零售量': quantity,
                    '零售额占比': round((revenue / total_revenue * 100), 2) if total_revenue > 0 else 0,
                    '零售量占比': round((quantity / total_quantity * 100), 2) if total_quantity > 0 else 0
                })
    
    # 添加所有平台合并的数据
    for time_period in set([key.split('_')[0] for key in data_dict.keys()]):
        # 合并该时间段所有平台的数据
        time_data = []
        for key, df in data_dict.items():
            if key.startswith(f"{time_period}_"):
                time_data.append(df)
        
        if time_data:
            combined_df = pd.concat(time_data, ignore_index=True)
            
            # 计算该时间段所有平台合并的总零售额和零售量
            combined_total_revenue = combined_df['零售额'].sum()
            combined_total_quantity = combined_df['零售量'].sum()
            
            for i, (min_price, max_price) in enumerate(price_ranges):
                if max_price == 999999:
                    mask = combined_df['成交均价'] >= min_price
                    segment_name = f"{min_price}+"
                else:
                    mask = (combined_df['成交均价'] >= min_price) & (combined_df['成交均价'] < max_price)
                    segment_name = f"{min_price}-{max_price}"
                
                segment_df = combined_df[mask]
                
                if len(segment_df) > 0:
                    revenue = segment_df['零售额'].sum()
                    quantity = segment_df['零售量'].sum()
                    
                    segment_data.append({
                        '时间段': time_period,
                        '平台': '所有平台',
                        '价位段': segment_name,
                        '零售额': revenue,
                        '零售量': quantity,
                        '零售额占比': round((revenue / combined_total_revenue * 100), 2) if combined_total_revenue > 0 else 0,
                        '零售量占比': round((quantity / combined_total_quantity * 100), 2) if combined_total_quantity > 0 else 0
                    })
    
    return pd.DataFrame(segment_data)

def calculate_brand_analysis(data_dict, top_n=10):
    """计算品牌分析"""
    if not data_dict:
        return None
    
    # 1. 计算各时间段各平台的品牌数据
    brand_data = []
    
    for key, df in data_dict.items():
        # 从键中提取时间段和平台信息
        time_period, platform = key.split('_')
        
        # 按品牌汇总数据
        brand_stats = df.groupby('品牌').agg({
            '零售额': 'sum',
            '零售量': 'sum'
        }).reset_index()
        
        brand_stats['时间段'] = time_period
        brand_stats['平台'] = platform
        
        # 计算该时间段该平台的总零售额和零售量
        total_revenue = df['零售额'].sum()
        total_quantity = df['零售量'].sum()
        
        # 计算占比
        brand_stats['零售额占比'] = (brand_stats['零售额'] / total_revenue * 100) if total_revenue > 0 else 0
        brand_stats['零售量占比'] = (brand_stats['零售量'] / total_quantity * 100) if total_quantity > 0 else 0
        
        brand_data.append(brand_stats)
    
    # 2. 添加所有平台合并的数据
    for time_period in set([key.split('_')[0] for key in data_dict.keys()]):
        # 合并该时间段所有平台的数据
        time_data = []
        for key, df in data_dict.items():
            if key.startswith(f"{time_period}_"):
                time_data.append(df)
        
        if time_data:
            combined_df = pd.concat(time_data, ignore_index=True)
            brand_stats_combined = combined_df.groupby('品牌').agg({
                '零售额': 'sum',
                '零售量': 'sum'
            }).reset_index()
            brand_stats_combined['时间段'] = time_period
            brand_stats_combined['平台'] = '所有平台'
            
            # 计算该时间段所有平台合并的总零售额和零售量
            total_revenue_combined = combined_df['零售额'].sum()
            total_quantity_combined = combined_df['零售量'].sum()
            
            # 计算占比
            brand_stats_combined['零售额占比'] = (brand_stats_combined['零售额'] / total_revenue_combined * 100) if total_revenue_combined > 0 else 0
            brand_stats_combined['零售量占比'] = (brand_stats_combined['零售量'] / total_quantity_combined * 100) if total_quantity_combined > 0 else 0
            
            brand_data.append(brand_stats_combined)
    
    if brand_data:
        all_brands = pd.concat(brand_data, ignore_index=True)
        return all_brands
    return None

def calculate_brand_price_segment_analysis(data_dict, price_ranges, top_brand_names):
    """计算TOP10品牌在不同价位段占整个市场该价位段的销售额占比"""
    if not data_dict:
        return None
    
    brand_segment_data = []
    
    for key, df in data_dict.items():
        # 从键中提取时间段和平台信息
        time_period, platform = key.split('_')
        
        for min_price, max_price in price_ranges:
            if max_price == 999999:
                mask = df['成交均价'] >= min_price
                segment_name = f"{min_price}+"
            else:
                mask = (df['成交均价'] >= min_price) & (df['成交均价'] < max_price)
                segment_name = f"{min_price}-{max_price}"
            
            # 整个市场在该价位段的数据
            market_segment_df = df[mask]
            # TOP10品牌在该价位段的数据
            top_brands_segment_df = market_segment_df[market_segment_df['品牌'].isin(top_brand_names)]
            
            if len(market_segment_df) > 0 and len(top_brands_segment_df) > 0:
                # 按品牌汇总TOP10品牌在该价位段的数据
                brand_segment_stats = top_brands_segment_df.groupby('品牌')['零售额'].sum().reset_index()
                brand_segment_stats['时间段'] = time_period
                brand_segment_stats['平台'] = platform
                brand_segment_stats['价位段'] = segment_name
                
                # 计算整个市场在该价位段的总零售额（分母）
                market_segment_total_revenue = market_segment_df['零售额'].sum()
                # 计算TOP10品牌各自占整个市场该价位段的占比
                brand_segment_stats['市场价位段占比'] = (brand_segment_stats['零售额'] / market_segment_total_revenue * 100) if market_segment_total_revenue > 0 else 0
                
                brand_segment_data.append(brand_segment_stats)
    
    # 添加所有平台合并的数据
    for time_period in set([key.split('_')[0] for key in data_dict.keys()]):
        # 合并该时间段所有平台的数据
        time_data = []
        for key, df in data_dict.items():
            if key.startswith(f"{time_period}_"):
                time_data.append(df)
        
        if time_data:
            combined_df = pd.concat(time_data, ignore_index=True)
            
            for min_price, max_price in price_ranges:
                if max_price == 999999:
                    mask = combined_df['成交均价'] >= min_price
                    segment_name = f"{min_price}+"
                else:
                    mask = (combined_df['成交均价'] >= min_price) & (combined_df['成交均价'] < max_price)
                    segment_name = f"{min_price}-{max_price}"
                
                # 整个市场在该价位段的数据
                market_segment_df = combined_df[mask]
                # TOP10品牌在该价位段的数据
                top_brands_segment_df = market_segment_df[market_segment_df['品牌'].isin(top_brand_names)]
                
                if len(market_segment_df) > 0 and len(top_brands_segment_df) > 0:
                    # 按品牌汇总TOP10品牌在该价位段的数据
                    brand_segment_stats = top_brands_segment_df.groupby('品牌')['零售额'].sum().reset_index()
                    brand_segment_stats['时间段'] = time_period
                    brand_segment_stats['平台'] = '所有平台'
                    brand_segment_stats['价位段'] = segment_name
                    
                    # 计算整个市场在该价位段的总零售额（分母）
                    market_segment_total_revenue = market_segment_df['零售额'].sum()
                    # 计算TOP10品牌各自占整个市场该价位段的占比
                    brand_segment_stats['市场价位段占比'] = (brand_segment_stats['零售额'] / market_segment_total_revenue * 100) if market_segment_total_revenue > 0 else 0
                    
                    brand_segment_data.append(brand_segment_stats)
    
    if brand_segment_data:
        return pd.concat(brand_segment_data, ignore_index=True)
    return None

def export_to_excel(data_dict, overview_df, price_segment_df, brand_df, brand_segment_df, top_brand_names):
    """将所有分析结果导出到Excel文件"""
    try:
        # 创建工作簿
        wb = Workbook()
        
        # 删除默认工作表
        wb.remove(wb.active)
        
        # 1. 原始数据工作表
        if data_dict:
            ws_raw = wb.create_sheet("原始数据")
            for key, df in data_dict.items():
                time_period, platform = key.split('_')
                ws_raw.append([f"=== {time_period}年{platform}平台数据 ==="])
                for row in dataframe_to_rows(df, index=False, header=True):
                    ws_raw.append(row)
                ws_raw.append([])  # 空行分隔
        
        # 2. 市场概览工作表
        if overview_df is not None:
            ws_overview = wb.create_sheet("市场概览")
            for row in dataframe_to_rows(overview_df, index=False, header=True):
                ws_overview.append(row)
        
        # 3. 价位段分析工作表
        if price_segment_df is not None:
            ws_price = wb.create_sheet("价位段分析")
            for row in dataframe_to_rows(price_segment_df, index=False, header=True):
                ws_price.append(row)
        
        # 4. 品牌分析工作表
        if brand_df is not None:
            ws_brand = wb.create_sheet("品牌分析")
            for row in dataframe_to_rows(brand_df, index=False, header=True):
                ws_brand.append(row)
        
        # 5. TOP10品牌价位段分析工作表
        if brand_segment_df is not None:
            ws_brand_segment = wb.create_sheet("TOP10品牌价位段分析")
            for row in dataframe_to_rows(brand_segment_df, index=False, header=True):
                ws_brand_segment.append(row)
        
        # 6. TOP10品牌汇总工作表
        if brand_df is not None and top_brand_names:
            ws_top10 = wb.create_sheet("TOP10品牌汇总")
            top10_data = brand_df[brand_df['品牌'].isin(top_brand_names)]
            if not top10_data.empty:
                for row in dataframe_to_rows(top10_data, index=False, header=True):
                    ws_top10.append(row)
        
        # 保存到内存
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        return output
        
    except Exception as e:
        st.error(f"导出Excel文件时出错: {str(e)}")
        return None

def main():
    # 主标题
    st.markdown('<h1 class="main-header">📊 市场数据分析工具</h1>', unsafe_allow_html=True)
    
    # 侧边栏配置
    st.sidebar.title("⚙️ 配置选项")
    
    # 时间段选择
    time_periods = st.sidebar.multiselect(
        "选择时间段",
        ["24", "25", "26", "27", "28"],
        default=["24", "25"]
    )
    
    # 平台选择
    platforms = st.sidebar.multiselect(
        "选择销售平台",
        ["京东", "天猫", "淘宝", "拼多多", "抖音"],
        default=["京东", "天猫"]
    )
    
    # 主页面标签
    tab1, tab2, tab3 = st.tabs(["📤 数据上传", "🧹 数据清洗", "📈 数据分析"])
    
    # 标签1: 数据上传
    with tab1:
        st.header("📤 数据上传")
        st.write("请上传不同时间段和平台的Excel市场数据文件")
        
        # 文件上传区域
        for time_period in time_periods:
            for platform in platforms:
                key = f"{time_period}_{platform}"
                
                with st.expander(f"上传 {time_period}年 {platform} 数据", expanded=True):
                    uploaded_file = st.file_uploader(
                        f"选择Excel文件 ({time_period}年 {platform})",
                        type=['xlsx', 'xls'],
                        key=key
                    )
                    
                    if uploaded_file is not None:
                        # 加载数据
                        df = load_excel_data(uploaded_file, time_period, platform)
                        
                        if df is not None:
                            st.session_state.uploaded_files[key] = df
                            
                            # 显示数据预览
                            st.success(f"✅ 成功加载 {time_period}年 {platform} 数据")
                            st.write(f"数据行数: {len(df)}")
                            st.write(f"数据列数: {len(df.columns)}")
                            
                            # 显示前5行数据
                            st.subheader("数据预览")
                            st.dataframe(df.head(), use_container_width=True)
                            
                            # 显示基本统计信息
                            st.subheader("基本统计信息")
                            col1, col2, col3 = st.columns(3)
                            
                            with col1:
                                st.metric("总零售额", f"¥{df['零售额'].sum():,.2f}")
                            with col2:
                                st.metric("总零售量", f"{df['零售量'].sum():,.0f}")
                            with col3:
                                # 平均成交价 = 总销售额 ÷ 总销售量
                                total_revenue = df['零售额'].sum()
                                total_quantity = df['零售量'].sum()
                                avg_price = total_revenue / total_quantity if total_quantity > 0 else 0
                                st.metric("平均成交价", f"¥{avg_price:,.2f}")
    
    # 标签2: 数据清洗
    with tab2:
        st.header("🧹 数据清洗")
        
        if not st.session_state.uploaded_files:
            st.warning("请先上传数据文件")
        else:
            st.write("输入关键词来过滤无效数据（多个关键词用逗号分隔）")
            
            # 关键词输入
            keywords = st.text_input(
                "输入过滤关键词",
                placeholder="例如: 测试, 示例, 无效, 广告",
                help="输入多个关键词用逗号分隔，包含这些关键词的商品将被删除"
            )
            
            if st.button("🧹 开始清洗数据", type="primary"):
                with st.spinner("正在清洗数据..."):
                    cleaned_data = {}
                    
                    for key, df in st.session_state.uploaded_files.items():
                        time_period, platform = key.split('_')
                        
                        # 清洗前的数据统计
                        before_count = len(df)
                        
                        # 清洗数据
                        cleaned_df = clean_data_by_keywords(df, keywords)
                        
                        # 清洗后的数据统计
                        after_count = len(cleaned_df)
                        removed_count = before_count - after_count
                        
                        cleaned_data[key] = cleaned_df
                        
                        # 显示清洗结果
                        st.success(f"✅ {time_period}年 {platform} 数据清洗完成")
                        st.write(f"清洗前: {before_count} 条记录")
                        st.write(f"清洗后: {after_count} 条记录")
                        st.write(f"删除: {removed_count} 条记录")
                        
                        if removed_count > 0:
                            st.write(f"删除比例: {removed_count/before_count*100:.1f}%")
                    
                    st.session_state.cleaned_data = cleaned_data
                    st.success("🎉 所有数据清洗完成！")
    
    # 标签3: 数据分析
    with tab3:
        st.header("📈 数据分析")
        
        # 初始化分析结果变量
        overview_df = None
        price_segment_df = None
        brand_df = None
        brand_segment_df = None
        top_brand_names = []
        
        # 选择使用原始数据还是清洗后的数据
        data_source = st.radio(
            "选择数据源",
            ["原始数据", "清洗后数据"],
            horizontal=True
        )
        
        if data_source == "原始数据":
            data_dict = st.session_state.uploaded_files
        else:
            data_dict = st.session_state.cleaned_data
        
        if not data_dict:
            st.warning("请先上传数据文件")
        else:
            # 分析选项
            analysis_type = st.selectbox(
                "选择分析类型",
                ["整体市场概览", "价位段分析", "品牌分析"]
            )
            
            if analysis_type == "整体市场概览":
                st.subheader("📊 整体市场概览")
                
                # 计算市场概览
                overview_df = calculate_market_overview(data_dict)
                
                if overview_df is not None:
                    # 显示数据表格
                    st.dataframe(overview_df, use_container_width=True)
                    
                    # 创建可视化图表
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        # 零售额对比图
                        fig_revenue = px.bar(
                            overview_df,
                            x='平台',
                            y='零售额',
                            color='时间段',
                            title='各平台零售额对比',
                            barmode='group'
                        )
                        st.plotly_chart(fig_revenue, use_container_width=True)
                    
                    with col2:
                        # 零售量对比图
                        fig_quantity = px.bar(
                            overview_df,
                            x='平台',
                            y='零售量',
                            color='时间段',
                            title='各平台零售量对比',
                            barmode='group'
                        )
                        st.plotly_chart(fig_quantity, use_container_width=True)
                    
                    # 同比分析
                    if len(time_periods) >= 2:
                        st.subheader("📈 同比变化分析")
                        
                        # 计算同比变化
                        pivot_df = overview_df.pivot(index='平台', columns='时间段', values='零售额')
                        
                        if len(pivot_df.columns) >= 2:
                            # 计算同比变化
                            time_cols = sorted(pivot_df.columns)
                            pivot_df['同比变化'] = (pivot_df[time_cols[-1]] - pivot_df[time_cols[-2]]) / pivot_df[time_cols[-2]] * 100
                            
                            st.write("零售额同比变化（%）")
                            st.dataframe(pivot_df[['同比变化']], use_container_width=True)
                            
                            # 同比变化图表
                            fig_yoy = px.bar(
                                pivot_df.reset_index(),
                                x='平台',
                                y='同比变化',
                                title='零售额同比变化',
                                color='同比变化',
                                color_continuous_scale='RdYlGn'
                            )
                            st.plotly_chart(fig_yoy, use_container_width=True)
            
            elif analysis_type == "价位段分析":
                st.subheader("💰 价位段分析")
                
                # 占比说明
                st.info("💡 占比说明：零售额占比和零售量占比是指该价位段在该时间段该平台占整个市场大盘的占比")
                
                # 价位段配置
                st.write("配置价位段区间（元）")
                col1, col2 = st.columns(2)
                
                with col1:
                    price_ranges_input = st.text_area(
                        "价位段配置",
                        value="0,100\n100,500\n500,1000\n1000,5000\n5000,10000\n10000,999999",
                        help="每行一个价位段，格式：最小值,最大值"
                    )
                
                with col2:
                    st.write("当前价位段配置：")
                    try:
                        price_ranges = []
                        for line in price_ranges_input.strip().split('\n'):
                            if line.strip():
                                min_price, max_price = map(float, line.strip().split(','))
                                price_ranges.append((min_price, max_price))
                        
                        for i, (min_price, max_price) in enumerate(price_ranges):
                            if max_price == 999999:
                                st.write(f"价位段{i+1}: ¥{min_price}+")
                            else:
                                st.write(f"价位段{i+1}: ¥{min_price}-¥{max_price}")
                    except:
                        st.error("价位段配置格式错误，请检查输入")
                        price_ranges = []
                
                if price_ranges and st.button("🔍 开始价位段分析"):
                    # 计算价位段分析
                    price_segment_df = calculate_price_segment_analysis(data_dict, price_ranges)
                    segment_df = price_segment_df
                    
                    if segment_df is not None:
                        # 显示数据表格
                        st.dataframe(segment_df, use_container_width=True)
                        
                        # 创建可视化图表
                        col1, col2 = st.columns(2)
                        
                        with col1:
                            # 零售额占比饼图
                            fig_revenue_pie = px.pie(
                                segment_df,
                                values='零售额占比',
                                names='价位段',
                                title='零售额价位段占比',
                                hole=0.3
                            )
                            st.plotly_chart(fig_revenue_pie, use_container_width=True)
                        
                        with col2:
                            # 零售量占比饼图
                            fig_quantity_pie = px.pie(
                                segment_df,
                                values='零售量占比',
                                names='价位段',
                                title='零售量价位段占比',
                                hole=0.3
                            )
                            st.plotly_chart(fig_quantity_pie, use_container_width=True)
                        
                        # 价位段变化趋势
                        if len(time_periods) >= 2:
                            st.subheader("📈 价位段占比变化趋势")
                            
                            # 按时间段和价位段汇总
                            trend_df = segment_df.groupby(['时间段', '价位段'])['零售额占比'].sum().reset_index()
                            
                            fig_trend = px.line(
                                trend_df,
                                x='时间段',
                                y='零售额占比',
                                color='价位段',
                                title='价位段占比变化趋势',
                                markers=True
                            )
                            st.plotly_chart(fig_trend, use_container_width=True)
            
            elif analysis_type == "品牌分析":
                st.subheader("🏷️ 品牌分析")
                
                # 1. TOP10品牌分析
                st.subheader("🏆 TOP10品牌分析")
                
                # 计算品牌分析
                brand_df = calculate_brand_analysis(data_dict)
                
                if brand_df is not None:
                    # 按总零售额排序，获取TOP10品牌
                    top_brands_total = brand_df.groupby('品牌')['零售额'].sum().sort_values(ascending=False).head(10)
                    top_brand_names = top_brands_total.index.tolist()
                    
                    # 显示TOP10品牌总览
                    st.write("**TOP10品牌总览（按总零售额排序）**")
                    st.info("💡 占比说明：零售额占比和零售量占比是指TOP10品牌在该时间段该平台占整个市场大盘的占比")
                    
                    # 按时间段和平台维度展示TOP10品牌占比
                    top_brands_detail = brand_df[brand_df['品牌'].isin(top_brand_names)].copy()
                    
                    # 创建汇总数据
                    brand_summary_data = []
                    
                    for time_period in sorted(top_brands_detail['时间段'].unique()):
                        for platform in sorted(top_brands_detail['平台'].unique()):
                            # 获取该时间段该平台的TOP10品牌数据
                            period_platform_data = top_brands_detail[
                                (top_brands_detail['时间段'] == time_period) & 
                                (top_brands_detail['平台'] == platform)
                            ]
                            
                            # 获取该时间段该平台的整个市场数据（用于计算占比分母）
                            market_data = brand_df[
                                (brand_df['时间段'] == time_period) & 
                                (brand_df['平台'] == platform)
                            ]
                            
                            if not period_platform_data.empty and not market_data.empty:
                                # 计算该时间段该平台的市场总零售额和零售量（分母）
                                market_total_revenue = market_data['零售额'].sum()
                                market_total_quantity = market_data['零售量'].sum()
                                
                                # 为每个TOP10品牌添加占比信息
                                for _, row in period_platform_data.iterrows():
                                    brand_summary_data.append({
                                        '时间段': time_period,
                                        '平台': platform,
                                        '品牌': row['品牌'],
                                        '零售额': row['零售额'],
                                        '零售量': row['零售量'],
                                        '零售额占比(%)': round(row['零售额'] / market_total_revenue * 100, 2) if market_total_revenue > 0 else 0,
                                        '零售量占比(%)': round(row['零售量'] / market_total_quantity * 100, 2) if market_total_quantity > 0 else 0
                                    })
                    
                    # 转换为DataFrame
                    if brand_summary_data:
                        top_brands_summary = pd.DataFrame(brand_summary_data)
                        # 按时间段、平台、零售额排序
                        top_brands_summary = top_brands_summary.sort_values(['时间段', '平台', '零售额'], ascending=[True, True, False])
                        st.dataframe(top_brands_summary, use_container_width=True)
                    else:
                        st.warning("暂无TOP10品牌数据")
                    
                    # TOP10品牌图表
                    if brand_summary_data:
                        # 选择特定时间段和平台进行可视化
                        available_periods = sorted(top_brands_summary['时间段'].unique())
                        available_platforms = sorted(top_brands_summary['平台'].unique())
                        
                        col1, col2 = st.columns(2)
                        with col1:
                            selected_period = st.selectbox("选择时间段", available_periods, key="brand_chart_period")
                        with col2:
                            selected_platform = st.selectbox("选择平台", available_platforms, key="brand_chart_platform")
                        
                        # 筛选数据
                        chart_data = top_brands_summary[
                            (top_brands_summary['时间段'] == selected_period) & 
                            (top_brands_summary['平台'] == selected_platform)
                        ].sort_values('零售额', ascending=True)  # 升序排列用于水平条形图
                        
                        if not chart_data.empty:
                            col1, col2 = st.columns(2)
                            
                            with col1:
                                # 零售额排名图
                                fig_revenue = px.bar(
                                    chart_data,
                                    x='零售额',
                                    y='品牌',
                                    orientation='h',
                                    title=f'{selected_period}年{selected_platform}平台TOP10品牌零售额',
                                    labels={'零售额': '零售额', '品牌': '品牌'}
                                )
                                st.plotly_chart(fig_revenue, use_container_width=True)
                            
                            with col2:
                                # 零售额占比图
                                fig_share = px.bar(
                                    chart_data,
                                    x='零售额占比(%)',
                                    y='品牌',
                                    orientation='h',
                                    title=f'{selected_period}年{selected_platform}平台TOP10品牌占市场大盘占比',
                                    labels={'零售额占比(%)': '市场占比(%)', '品牌': '品牌'}
                                )
                                st.plotly_chart(fig_share, use_container_width=True)
                        else:
                            st.info(f"暂无{selected_period}年{selected_platform}平台的TOP10品牌数据")
                    
                    # 2. 价位段分析
                    st.subheader("💰 TOP10品牌价位段分析")
                    
                    # 价位段配置
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        price_ranges_input_brand = st.text_area(
                            "价位段配置",
                            value="0,100\n100,500\n500,1000\n1000,5000\n5000,10000\n10000,999999",
                            help="每行一个价位段，格式：最小值,最大值",
                            key="brand_price_ranges"
                        )
                    
                    with col2:
                        st.write("当前价位段配置：")
                        try:
                            price_ranges_brand = []
                            for line in price_ranges_input_brand.strip().split('\n'):
                                if line.strip():
                                    min_price, max_price = map(float, line.strip().split(','))
                                    price_ranges_brand.append((min_price, max_price))
                            
                            for i, (min_price, max_price) in enumerate(price_ranges_brand):
                                if max_price == 999999:
                                    st.write(f"价位段{i+1}: ¥{min_price}+")
                                else:
                                    st.write(f"价位段{i+1}: ¥{min_price}-¥{max_price}")
                        except:
                            st.error("价位段配置格式错误，请检查输入")
                            price_ranges_brand = []
                    
                    if price_ranges_brand and st.button("🔍 开始品牌价位段分析", key="brand_analysis_btn"):
                        # 计算TOP10品牌价位段分析
                        brand_segment_df = calculate_brand_price_segment_analysis(data_dict, price_ranges_brand, top_brand_names)
                        
                        if brand_segment_df is not None:
                            # 显示数据表格
                            st.write("**TOP10品牌在各价位段占整个市场该价位段的销售额占比**")
                            st.dataframe(brand_segment_df, use_container_width=True)
                            
                            # 创建热力图：TOP10品牌在各价位段的分布
                            top_brand_segment = brand_segment_df[brand_segment_df['品牌'].isin(top_brand_names)]
                            
                            if not top_brand_segment.empty:
                                # 创建热力图
                                pivot_brand_segment = top_brand_segment.pivot_table(
                                    index='品牌',
                                    columns='价位段',
                                    values='市场价位段占比',
                                    aggfunc='mean',
                                    fill_value=0
                                )
                                
                                fig_heatmap = px.imshow(
                                    pivot_brand_segment,
                                    title='TOP10品牌在各价位段占市场的销售额占比(%)',
                                    aspect='auto',
                                    color_continuous_scale='Blues'
                                )
                                st.plotly_chart(fig_heatmap, use_container_width=True)
                    
                    # 3. 变化趋势分析
                    if len(time_periods) >= 2:
                        st.subheader("📈 品牌占比变化趋势")
                        
                        # 按时间段汇总TOP10品牌
                        top_brand_trend = brand_df[brand_df['品牌'].isin(top_brand_names)]
                        
                        # 创建品牌占比变化趋势图
                        fig_brand_trend = px.line(
                            top_brand_trend,
                            x='时间段',
                            y='零售额占比',
                            color='品牌',
                            title='TOP10品牌零售额占比变化趋势',
                            markers=True
                        )
                        fig_brand_trend.update_layout(
                            xaxis_title="时间段",
                            yaxis_title="零售额占比 (%)"
                        )
                        st.plotly_chart(fig_brand_trend, use_container_width=True)
                        
                        # 显示TOP10品牌在各时间段的占比数据
                        st.write("**TOP10品牌在各时间段的零售额占比**")
                        trend_pivot = top_brand_trend.pivot_table(
                            index='品牌',
                            columns='时间段',
                            values='零售额占比',
                            aggfunc='sum',
                            fill_value=0
                        )
                        st.dataframe(trend_pivot, use_container_width=True)
                
                # 数据导出功能
                st.markdown("---")
                st.subheader("📥 数据导出")
                
                if st.button("📊 导出所有分析结果到Excel", type="primary"):
                    with st.spinner("正在生成Excel文件..."):
                        # 调用导出函数
                        excel_output = export_to_excel(
                            data_dict, 
                            overview_df, 
                            price_segment_df, 
                            brand_df, 
                            brand_segment_df, 
                            top_brand_names
                        )
                        
                        if excel_output:
                            # 生成文件名
                            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                            filename = f"市场数据分析报告_{timestamp}.xlsx"
                            
                            # 提供下载按钮
                            st.download_button(
                                label="💾 下载Excel文件",
                                data=excel_output.getvalue(),
                                file_name=filename,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )
                            st.success(f"✅ Excel文件已生成，包含 {len(data_dict)} 个数据源的分析结果")
                        else:
                            st.error("❌ 导出失败，请检查数据")

if __name__ == "__main__":
    main()
