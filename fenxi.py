import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import json
from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for, session
from werkzeug.utils import secure_filename
import tempfile
import shutil
from datetime import datetime
import re

app = Flask(__name__)
app.secret_key = os.urandom(24)
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
app.config['ALLOWED_EXTENSIONS'] = {'xlsx', 'xls'}
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max upload size

# 创建上传目录
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# 创建模板目录
templates_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates')
os.makedirs(templates_dir, exist_ok=True)

# 全局变量存储数据
all_data = {}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': '没有选择文件'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '没有选择文件'}), 400
    
    if not allowed_file(file.filename):
        return jsonify({'error': '不支持的文件格式'}), 400
    
    platform = request.form.get('platform')
    time_period = request.form.get('time_period')
    
    if not platform or not time_period:
        return jsonify({'error': '请选择平台和时间段'}), 400
    
    filename = secure_filename(file.filename)
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{platform}_{time_period}_{filename}")
    file.save(file_path)
    
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        
        # 检查必要的列是否存在
        required_columns = ['商品名称', '商品链接', '零售额', '零售量', '成交均价', '品牌']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            os.remove(file_path)  # 删除不符合要求的文件
            return jsonify({'error': f'Excel文件缺少必要的列: {", ".join(missing_columns)}'}), 400
        
        # 数据预处理
        df['零售额'] = pd.to_numeric(df['零售额'], errors='coerce')
        df['零售量'] = pd.to_numeric(df['零售量'], errors='coerce')
        df['成交均价'] = pd.to_numeric(df['成交均价'], errors='coerce')
        
        # 存储数据
        key = f"{platform}_{time_period}"
        all_data[key] = df
        
        return jsonify({
            'success': True,
            'message': f'成功上传 {platform} 平台 {time_period} 时间段的数据',
            'rows': len(df),
            'columns': list(df.columns),
            'key': key
        })
    
    except Exception as e:
        if os.path.exists(file_path):
            os.remove(file_path)
        return jsonify({'error': f'处理文件时出错: {str(e)}'}), 500

@app.route('/api/datasets', methods=['GET'])
def get_datasets():
    # 获取所有已上传的数据集
    dataset_list = []
    for key, df in all_data.items():
        platform, time_period = key.split('_', 1)
        dataset_list.append({
            'platform': platform,
            'time_period': time_period,
            'count': len(df),
            'upload_time': datetime.now().isoformat()
        })
    return jsonify({'datasets': dataset_list})

@app.route('/data_cleaning', methods=['GET', 'POST'])
def data_cleaning():
    if request.method == 'GET':
        # 获取所有已上传的数据集
        datasets = list(all_data.keys())
        return render_template('data_cleaning.html', datasets=datasets)
    
    elif request.method == 'POST':
        data = request.json
        dataset_keys = data.get('datasets', [])
        keywords_text = data.get('keywords', '')
        
        if not dataset_keys:
            return jsonify({'error': '请选择至少一个数据集'}), 400
        
        if not keywords_text.strip():
            return jsonify({'error': '请输入至少一个关键词'}), 400
        
        # 将关键词文本拆分为列表
        keywords = [kw.strip() for kw in keywords_text.split(',') if kw.strip()]
        
        if not keywords:
            return jsonify({'error': '请输入有效的关键词'}), 400
        
        results = []
        
        for dataset_key in dataset_keys:
            if dataset_key not in all_data:
                continue
                
            df = all_data[dataset_key].copy()
            original_count = len(df)
            
            # 根据关键词过滤数据
            for keyword in keywords:
                df = df[~df['商品名称'].str.contains(keyword, case=False, na=False)]
            
            cleaned_count = len(df)
            removed_count = original_count - cleaned_count
            
            # 更新数据集
            all_data[dataset_key] = df
            
            # 解析平台和时间段
            platform, time_period = dataset_key.split('_', 1)
            
            # 添加到结果列表
            results.append({
                'platform': platform,
                'time_period': time_period,
                'original_count': original_count,
                'cleaned_count': cleaned_count,
                'removed_count': removed_count,
                'removed_percentage': round(removed_count / original_count * 100, 2) if original_count > 0 else 0
            })
        
        return jsonify({
            'success': True,
            'message': f'成功清洗 {len(results)} 个数据集',
            'results': results
        })

@app.route('/analysis', methods=['GET'])
def analysis():
    datasets = list(all_data.keys())
    return render_template('analysis.html', datasets=datasets)

@app.route('/api/market_overview', methods=['POST'])
def market_overview():
    data = request.json
    time_periods = data.get('time_periods', [])
    platforms = data.get('platforms', [])
    
    if not time_periods or not platforms:
        return jsonify({'error': '请选择至少一个时间段和平台'}), 400
    
    results = {}
    
    # 整体市场数据分析
    for time_period in time_periods:
        time_data = {}
        
        # 各平台数据
        for platform in platforms:
            key = f"{platform}_{time_period}"
            if key in all_data:
                df = all_data[key]
                time_data[platform] = {
                    '零售额': float(df['零售额'].sum()),
                    '零售量': int(df['零售量'].sum()),
                    '成交均价': float(df['零售额'].sum() / df['零售量'].sum() if df['零售量'].sum() > 0 else 0)
                }
        
        # 所有平台合并数据
        if time_data:
            total_sales = sum(data['零售额'] for data in time_data.values())
            total_volume = sum(data['零售量'] for data in time_data.values())
            avg_price = total_sales / total_volume if total_volume > 0 else 0
            
            time_data['总计'] = {
                '零售额': float(total_sales),
                '零售量': int(total_volume),
                '成交均价': float(avg_price)
            }
        
        results[time_period] = time_data
    
    # 计算同比变化
    if len(time_periods) > 1:
        time_periods.sort()
        yoy_changes = {}
        
        for i in range(1, len(time_periods)):
            current = time_periods[i]
            previous = time_periods[i-1]
            
            if previous in results and current in results:
                platform_changes = {}
                
                for platform in platforms + ['总计']:
                    if platform in results[previous] and platform in results[current]:
                        prev_data = results[previous][platform]
                        curr_data = results[current][platform]
                        
                        platform_changes[platform] = {
                            '零售额变化率': (curr_data['零售额'] - prev_data['零售额']) / prev_data['零售额'] * 100 if prev_data['零售额'] > 0 else 0,
                            '零售量变化率': (curr_data['零售量'] - prev_data['零售量']) / prev_data['零售量'] * 100 if prev_data['零售量'] > 0 else 0,
                            '成交均价变化率': (curr_data['成交均价'] - prev_data['成交均价']) / prev_data['成交均价'] * 100 if prev_data['成交均价'] > 0 else 0
                        }
                
                yoy_changes[f"{previous}_to_{current}"] = platform_changes
        
        results['同比变化'] = yoy_changes
    
    return jsonify(results)

@app.route('/api/price_range_analysis', methods=['POST'])
def price_range_analysis():
    data = request.json
    time_periods = data.get('time_periods', [])
    platforms = data.get('platforms', [])
    price_ranges = data.get('price_ranges', [])
    
    if not time_periods or not platforms or not price_ranges:
        return jsonify({'error': '请选择时间段、平台和价格区间'}), 400
    
    # 确保价格区间是有序的
    price_ranges.sort(key=lambda x: x['min'])
    
    results = {}
    
    for time_period in time_periods:
        time_results = {}
        
        # 各平台数据
        for platform in platforms:
            key = f"{platform}_{time_period}"
            if key in all_data:
                df = all_data[key]
                
                # 按价格区间分组
                ranges_data = {}
                for price_range in price_ranges:
                    min_price = price_range['min']
                    max_price = price_range['max']
                    range_name = f"{min_price}-{max_price}"
                    
                    # 筛选价格区间内的数据
                    if max_price == 'max':
                        range_df = df[df['成交均价'] >= min_price]
                    else:
                        range_df = df[(df['成交均价'] >= min_price) & (df['成交均价'] < float(max_price))]
                    
                    ranges_data[range_name] = {
                        '零售额': float(range_df['零售额'].sum()),
                        '零售量': int(range_df['零售量'].sum())
                    }
                
                # 计算占比
                total_sales = df['零售额'].sum()
                total_volume = df['零售量'].sum()
                
                for range_name, range_data in ranges_data.items():
                    range_data['零售额占比'] = range_data['零售额'] / total_sales * 100 if total_sales > 0 else 0
                    range_data['零售量占比'] = range_data['零售量'] / total_volume * 100 if total_volume > 0 else 0
                
                time_results[platform] = ranges_data
        
        # 所有平台合并数据
        if time_results:
            all_platforms_data = {}
            
            # 合并所有平台数据
            for price_range in price_ranges:
                range_name = f"{price_range['min']}-{price_range['max']}"
                all_platforms_data[range_name] = {
                    '零售额': sum(platform_data.get(range_name, {}).get('零售额', 0) for platform_data in time_results.values()),
                    '零售量': sum(platform_data.get(range_name, {}).get('零售量', 0) for platform_data in time_results.values())
                }
            
            # 计算占比
            total_sales = sum(data['零售额'] for range_data in all_platforms_data.values())
            total_volume = sum(data['零售量'] for range_data in all_platforms_data.values())
            
            for range_name, range_data in all_platforms_data.items():
                range_data['零售额占比'] = range_data['零售额'] / total_sales * 100 if total_sales > 0 else 0
                range_data['零售量占比'] = range_data['零售量'] / total_volume * 100 if total_volume > 0 else 0
            
            time_results['总计'] = all_platforms_data
        
        results[time_period] = time_results
    
    # 计算价位段占比变化
    if len(time_periods) > 1:
        time_periods.sort()
        changes = {}
        
        for i in range(1, len(time_periods)):
            current = time_periods[i]
            previous = time_periods[i-1]
            
            if previous in results and current in results:
                platform_changes = {}
                
                for platform in platforms + ['总计']:
                    if platform in results[previous] and platform in results[current]:
                        prev_data = results[previous][platform]
                        curr_data = results[current][platform]
                        
                        range_changes = {}
                        for price_range in price_ranges:
                            range_name = f"{price_range['min']}-{price_range['max']}"
                            
                            if range_name in prev_data and range_name in curr_data:
                                range_changes[range_name] = {
                                    '零售额占比变化': curr_data[range_name]['零售额占比'] - prev_data[range_name]['零售额占比'],
                                    '零售量占比变化': curr_data[range_name]['零售量占比'] - prev_data[range_name]['零售量占比']
                                }
                        
                        platform_changes[platform] = range_changes
                
                changes[f"{previous}_to_{current}"] = platform_changes
        
        results['占比变化'] = changes
    
    return jsonify(results)

@app.route('/api/brand_analysis', methods=['POST'])
def brand_analysis():
    data = request.json
    time_periods = data.get('time_periods', [])
    platforms = data.get('platforms', [])
    price_ranges = data.get('price_ranges', [])
    
    if not time_periods or not platforms:
        return jsonify({'error': '请选择时间段和平台'}), 400
    
    results = {}
    
    # 确保价格区间是有序的
    if price_ranges:
        price_ranges.sort(key=lambda x: x['min'])
    
    for time_period in time_periods:
        time_results = {}
        
        # 各平台数据
        for platform in platforms:
            key = f"{platform}_{time_period}"
            if key in all_data:
                df = all_data[key]
                
                # 按品牌分组
                brand_data = df.groupby('品牌').agg({
                    '零售额': 'sum',
                    '零售量': 'sum'
                }).reset_index()
                
                # 计算占比
                total_sales = df['零售额'].sum()
                total_volume = df['零售量'].sum()
                
                brand_data['零售额占比'] = brand_data['零售额'] / total_sales * 100 if total_sales > 0 else 0
                brand_data['零售量占比'] = brand_data['零售量'] / total_volume * 100 if total_volume > 0 else 0
                
                # 获取TOP10品牌
                top10_brands = brand_data.sort_values('零售额', ascending=False).head(10)
                
                # 转换为字典
                brands_dict = {}
                for _, row in top10_brands.iterrows():
                    brands_dict[row['品牌']] = {
                        '零售额': float(row['零售额']),
                        '零售量': int(row['零售量']),
                        '零售额占比': float(row['零售额占比']),
                        '零售量占比': float(row['零售量占比'])
                    }
                
                time_results[platform] = brands_dict
                
                # 如果有价格区间，分析每个价格区间的TOP10品牌
                if price_ranges:
                    price_range_brands = {}
                    
                    for price_range in price_ranges:
                        min_price = price_range['min']
                        max_price = price_range['max']
                        range_name = f"{min_price}-{max_price}"
                        
                        # 筛选价格区间内的数据
                        if max_price == 'max':
                            range_df = df[df['成交均价'] >= min_price]
                        else:
                            range_df = df[(df['成交均价'] >= min_price) & (df['成交均价'] < float(max_price))]
                        
                        # 按品牌分组
                        range_brand_data = range_df.groupby('品牌').agg({
                            '零售额': 'sum',
                            '零售量': 'sum'
                        }).reset_index()
                        
                        # 计算占比
                        range_total_sales = range_df['零售额'].sum()
                        
                        range_brand_data['零售额占比'] = range_brand_data['零售额'] / range_total_sales * 100 if range_total_sales > 0 else 0
                        
                        # 获取TOP10品牌
                        range_top10_brands = range_brand_data.sort_values('零售额', ascending=False).head(10)
                        
                        # 转换为字典
                        range_brands_dict = {}
                        for _, row in range_top10_brands.iterrows():
                            range_brands_dict[row['品牌']] = {
                                '零售额': float(row['零售额']),
                                '零售额占比': float(row['零售额占比'])
                            }
                        
                        price_range_brands[range_name] = range_brands_dict
                    
                    time_results[f"{platform}_价位段"] = price_range_brands
        
        # 所有平台合并数据
        if time_results:
            # 合并所有平台的品牌数据
            all_brands = {}
            for platform_data in [data for platform, data in time_results.items() if not platform.endswith('_价位段')]:
                for brand, brand_data in platform_data.items():
                    if brand not in all_brands:
                        all_brands[brand] = {
                            '零售额': 0,
                            '零售量': 0
                        }
                    all_brands[brand]['零售额'] += brand_data['零售额']
                    all_brands[brand]['零售量'] += brand_data['零售量']
            
            # 计算占比
            total_sales = sum(data['零售额'] for data in all_brands.values())
            total_volume = sum(data['零售量'] for data in all_brands.values())
            
            for brand, brand_data in all_brands.items():
                brand_data['零售额占比'] = brand_data['零售额'] / total_sales * 100 if total_sales > 0 else 0
                brand_data['零售量占比'] = brand_data['零售量'] / total_volume * 100 if total_volume > 0 else 0
            
            # 获取TOP10品牌
            top10_all_brands = {k: v for k, v in sorted(all_brands.items(), key=lambda item: item[1]['零售额'], reverse=True)[:10]}
            
            time_results['总计'] = top10_all_brands
            
            # 如果有价格区间，分析所有平台合并的每个价格区间的TOP10品牌
            if price_ranges:
                all_price_range_brands = {}
                
                # 合并所有平台的数据
                all_df = pd.concat([all_data[f"{platform}_{time_period}"] for platform in platforms if f"{platform}_{time_period}" in all_data])
                
                for price_range in price_ranges:
                    min_price = price_range['min']
                    max_price = price_range['max']
                    range_name = f"{min_price}-{max_price}"
                    
                    # 筛选价格区间内的数据
                    if max_price == 'max':
                        range_df = all_df[all_df['成交均价'] >= min_price]
                    else:
                        range_df = all_df[(all_df['成交均价'] >= min_price) & (all_df['成交均价'] < float(max_price))]
                    
                    # 按品牌分组
                    range_brand_data = range_df.groupby('品牌').agg({
                        '零售额': 'sum',
                        '零售量': 'sum'
                    }).reset_index()
                    
                    # 计算占比
                    range_total_sales = range_df['零售额'].sum()
                    
                    range_brand_data['零售额占比'] = range_brand_data['零售额'] / range_total_sales * 100 if range_total_sales > 0 else 0
                    
                    # 获取TOP10品牌
                    range_top10_brands = range_brand_data.sort_values('零售额', ascending=False).head(10)
                    
                    # 转换为字典
                    range_brands_dict = {}
                    for _, row in range_top10_brands.iterrows():
                        range_brands_dict[row['品牌']] = {
                            '零售额': float(row['零售额']),
                            '零售额占比': float(row['零售额占比'])
                        }
                    
                    all_price_range_brands[range_name] = range_brands_dict
                
                time_results['总计_价位段'] = all_price_range_brands
        
        results[time_period] = time_results
    
    # 计算品牌占比变化
    if len(time_periods) > 1:
        time_periods.sort()
        changes = {}
        
        for i in range(1, len(time_periods)):
            current = time_periods[i]
            previous = time_periods[i-1]
            
            if previous in results and current in results:
                platform_changes = {}
                
                for platform in platforms + ['总计']:
                    if platform in results[previous] and platform in results[current]:
                        prev_data = results[previous][platform]
                        curr_data = results[current][platform]
                        
                        # 获取两个时间段的所有品牌
                        all_brands = set(list(prev_data.keys()) + list(curr_data.keys()))
                        
                        brand_changes = {}
                        for brand in all_brands:
                            if brand in prev_data and brand in curr_data:
                                brand_changes[brand] = {
                                    '零售额占比变化': curr_data[brand]['零售额占比'] - prev_data[brand]['零售额占比'],
                                    '零售量占比变化': curr_data[brand]['零售量占比'] - prev_data[brand]['零售量占比']
                                }
                        
                        platform_changes[platform] = brand_changes
                
                # 如果有价格区间，计算每个价格区间的品牌占比变化
                if price_ranges:
                    for platform in platforms + ['总计']:
                        platform_price_key = f"{platform}_价位段"
                        if platform_price_key in results[previous] and platform_price_key in results[current]:
                            prev_price_data = results[previous][platform_price_key]
                            curr_price_data = results[current][platform_price_key]
                            
                            price_range_changes = {}
                            
                            for price_range in price_ranges:
                                range_name = f"{price_range['min']}-{price_range['max']}"
                                
                                if range_name in prev_price_data and range_name in curr_price_data:
                                    prev_range_data = prev_price_data[range_name]
                                    curr_range_data = curr_price_data[range_name]
                                    
                                    # 获取两个时间段的所有品牌
                                    all_range_brands = set(list(prev_range_data.keys()) + list(curr_range_data.keys()))
                                    
                                    range_brand_changes = {}
                                    for brand in all_range_brands:
                                        if brand in prev_range_data and brand in curr_range_data:
                                            range_brand_changes[brand] = {
                                                '零售额占比变化': curr_range_data[brand]['零售额占比'] - prev_range_data[brand]['零售额占比']
                                            }
                                    
                                    price_range_changes[range_name] = range_brand_changes
                            
                            platform_changes[f"{platform}_价位段"] = price_range_changes
                
                changes[f"{previous}_to_{current}"] = platform_changes
        
        results['占比变化'] = changes
    
    return jsonify(results)

@app.route('/templates/<path:filename>')
def serve_template(filename):
    return render_template(filename)

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5001)