import pandas as pd
import numpy as np
from datetime import datetime

def create_sample_data():
    """创建示例市场数据"""
    
    # 品牌列表
    brands = ['苹果', '华为', '小米', 'OPPO', 'vivo', '三星', '一加', '魅族', '联想', '荣耀']
    
    # 平台列表
    platforms = ['京东', '天猫', '淘宝']
    
    # 时间段
    time_periods = ['24', '25']
    
    # 创建示例数据
    sample_data = []
    
    for time_period in time_periods:
        for platform in platforms:
            # 每个平台每个时间段生成100-200条记录
            num_records = np.random.randint(100, 201)
            
            for i in range(num_records):
                # 随机选择品牌
                brand = np.random.choice(brands, p=[0.25, 0.20, 0.15, 0.12, 0.10, 0.08, 0.05, 0.02, 0.02, 0.01])
                
                # 生成价格（基于品牌调整）
                if brand in ['苹果', '华为']:
                    base_price = np.random.randint(3000, 12000)
                elif brand in ['小米', 'OPPO', 'vivo']:
                    base_price = np.random.randint(1500, 6000)
                else:
                    base_price = np.random.randint(800, 4000)
                
                # 添加随机波动
                price = base_price + np.random.randint(-200, 200)
                price = max(100, price)  # 确保价格为正
                
                # 生成销量（基于价格和品牌调整）
                if price < 1000:
                    quantity = np.random.randint(50, 200)
                elif price < 3000:
                    quantity = np.random.randint(20, 100)
                else:
                    quantity = np.random.randint(5, 50)
                
                # 计算零售额
                revenue = price * quantity
                
                # 生成商品名称
                product_types = ['手机', '平板', '笔记本', '智能手表', '耳机']
                product_type = np.random.choice(product_types)
                
                # 添加一些无效数据用于演示清洗功能
                if np.random.random() < 0.1:  # 10%的概率生成无效数据
                    product_name = f"测试{product_type}_{brand}_{i}"
                elif np.random.random() < 0.05:  # 5%的概率生成广告数据
                    product_name = f"广告{product_type}_{brand}_{i}"
                else:
                    product_name = f"{brand} {product_type} {i+1}代"
                
                # 生成商品链接
                product_link = f"https://{platform.lower()}.com/product/{brand}_{product_type}_{i}"
                
                sample_data.append({
                    '商品名称': product_name,
                    '商品链接': product_link,
                    '零售额': revenue,
                    '零售量': quantity,
                    '品牌': brand
                })
    
    return pd.DataFrame(sample_data)

def create_platform_specific_files():
    """为每个平台和时间段创建单独的Excel文件"""
    
    # 品牌列表
    brands = ['苹果', '华为', '小米', 'OPPO', 'vivo', '三星', '一加', '魅族', '联想', '荣耀']
    
    # 平台列表
    platforms = ['京东', '天猫', '淘宝']
    
    # 时间段
    time_periods = ['24', '25']
    
    for time_period in time_periods:
        for platform in platforms:
            # 创建示例数据
            sample_data = []
            
            # 每个平台每个时间段生成80-150条记录
            num_records = np.random.randint(80, 151)
            
            for i in range(num_records):
                # 随机选择品牌
                brand = np.random.choice(brands, p=[0.25, 0.20, 0.15, 0.12, 0.10, 0.08, 0.05, 0.02, 0.02, 0.01])
                
                # 生成价格（基于品牌调整）
                if brand in ['苹果', '华为']:
                    base_price = np.random.randint(3000, 12000)
                elif brand in ['小米', 'OPPO', 'vivo']:
                    base_price = np.random.randint(1500, 6000)
                else:
                    base_price = np.random.randint(800, 4000)
                
                # 添加随机波动
                price = base_price + np.random.randint(-200, 200)
                price = max(100, price)  # 确保价格为正
                
                # 生成销量（基于价格和品牌调整）
                if price < 1000:
                    quantity = np.random.randint(50, 200)
                elif price < 3000:
                    quantity = np.random.randint(20, 100)
                else:
                    quantity = np.random.randint(5, 50)
                
                # 计算零售额
                revenue = price * quantity
                
                # 生成商品名称
                product_types = ['手机', '平板', '笔记本', '智能手表', '耳机']
                product_type = np.random.choice(product_types)
                
                # 添加一些无效数据用于演示清洗功能
                if np.random.random() < 0.1:  # 10%的概率生成无效数据
                    product_name = f"测试{product_type}_{brand}_{i}"
                elif np.random.random() < 0.05:  # 5%的概率生成广告数据
                    product_name = f"广告{product_type}_{brand}_{i}"
                else:
                    product_name = f"{brand} {product_type} {i+1}代"
                
                # 生成商品链接
                product_link = f"https://{platform.lower()}.com/product/{brand}_{product_type}_{i}"
                
                sample_data.append({
                    '商品名称': product_name,
                    '商品链接': product_link,
                    '零售额': revenue,
                    '零售量': quantity,
                    '品牌': brand
                })
            
            # 创建DataFrame
            df = pd.DataFrame(sample_data)
            
            # 保存为Excel文件
            filename = f"示例数据_{time_period}年_{platform}.xlsx"
            df.to_excel(filename, index=False)
            print(f"✅ 已创建: {filename} (包含 {len(df)} 条记录)")

if __name__ == "__main__":
    print("🚀 开始创建示例数据文件...")
    
    # 创建单独的平台文件
    create_platform_specific_files()
    
    # 创建合并的示例文件
    print("\n📊 创建合并示例数据...")
    combined_df = create_sample_data()
    combined_df.to_excel("示例数据_合并.xlsx", index=False)
    print(f"✅ 已创建: 示例数据_合并.xlsx (包含 {len(combined_df)} 条记录)")
    
    print("\n🎉 所有示例数据文件创建完成！")
    print("\n📁 文件列表:")
    print("- 示例数据_24年_京东.xlsx")
    print("- 示例数据_24年_天猫.xlsx") 
    print("- 示例数据_24年_淘宝.xlsx")
    print("- 示例数据_25年_京东.xlsx")
    print("- 示例数据_25年_天猫.xlsx")
    print("- 示例数据_25年_淘宝.xlsx")
    print("- 示例数据_合并.xlsx")
    
    print("\n💡 现在可以使用这些文件来测试市场数据分析工具了！")
