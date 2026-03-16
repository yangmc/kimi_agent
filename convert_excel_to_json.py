#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国际展会信息 - Excel转JSON转换脚本 (V2.0 - 大行业分类版)
===========================================================
使用方法:
    python convert_excel_to_json.py <输入Excel文件路径> [输出JSON文件路径]

示例:
    python convert_excel_to_json.py ./展会数据.xlsx ./output.json

JSON数据协议说明:
=================
{
  "metadata": {
    "version": "数据版本",
    "last_updated": "最后更新时间",
    "description": "数据描述",
    "total_categories": 大行业数量,
    "total_industries": 细分行业数量,
    "total_expos": 展会总数,
    "total_companies": 公司总数
  },
  "categories": [
    {
      "id": "大行业英文标识符",
      "name": "大行业中文名称",
      "icon": "行业emoji图标",
      "expo_count": 展会数量,
      "company_count": 公司数量,
      "industries": [
        {
          "name": "细分行业名称",
          "expos": [
            {
              "name": "展会名称",
              "frequency": "届数",
              "date": "举办时间",
              "location": "举办地点",
              "scale": "展商规模",
              "website": "官网URL（自动添加https://前缀）"
            }
          ],
          "companies": [
            {
              "name": "公司名称",
              "contact": "联系方式",
              "wechat": "公众号"
            }
          ]
        }
      ]
    }
  ]
}

大行业分类映射:
===============
- 重工业与机械制造: 机械, 工业机械, 机床, 机床展, 金属, 五金, 焊接切割, 矿业, 工业, 工业自动化与机器人展会, 包装机械展, 印刷机械展
- 建筑与建材: 建材, 石材, 暖通, 照明, 家具, 家居, 木业, 林业, 公共工程
- 能源与电力: 能源, 电力, 环保
- 化工与材料: 化工, 精细化工, 塑料橡胶, 涂料, 纸业
- 包装与印刷: 包装, 印刷, 包装与印刷类, 印刷机械展, 包装机械展
- 电子与科技: 消费电子, 电子元器件, 智能硬件, 计算机, 软件, 通讯, 无人机, 航空航天
- 消费品与零售: 消费品, 礼品, 办公用品, 家电, 宠物用品, 钓具, 殡葬品
- 时尚与服饰: 服饰, 鞋革, 珠宝首饰
- 服务业: 旅游, 酒店, 物流运输, 安防, 安全, 质量, 教育, 广告, 媒体
- 农业与食品: 农业
- 文化与艺术: 艺术, 设计, 图书, 历史
- 海事: 海事
"""

import pandas as pd
import json
import sys
import os
from datetime import datetime


# 大行业分类映射
CATEGORY_MAPPING = {
    '重工业与机械制造': [
        '机械', '工业机械', '机床', '机床展', '金属', '五金',
        '焊接切割', '矿业', '工业', '工业自动化与机器人展会', 
        '包装机械展', '印刷机械展'
    ],
    '建筑与建材': [
        '建材', '石材', '暖通', '照明', '家具', '家居', '木业', '林业', '公共工程'
    ],
    '能源与电力': ['能源', '电力', '环保'],
    '化工与材料': ['化工', '精细化工', '塑料橡胶', '涂料', '纸业'],
    '包装与印刷': ['包装', '印刷', '包装与印刷类', '印刷机械展', '包装机械展'],
    '电子与科技': [
        '消费电子', '电子元器件', '智能硬件', '计算机', '软件', '通讯', '无人机', '航空航天'
    ],
    '消费品与零售': ['消费品', '礼品', '办公用品', '家电', '宠物用品', '钓具', '殡葬品'],
    '时尚与服饰': ['服饰', '鞋革', '珠宝首饰'],
    '服务业': ['旅游', '酒店', '物流运输', '安防', '安全', '质量', '教育', '广告', '媒体'],
    '农业与食品': ['农业'],
    '文化与艺术': ['艺术', '设计', '图书', '历史'],
    '海事': ['海事']
}

# 大行业图标
CATEGORY_ICONS = {
    '重工业与机械制造': '⚙️',
    '建筑与建材': '🏗️',
    '能源与电力': '⚡',
    '化工与材料': '⚗️',
    '包装与印刷': '📦',
    '电子与科技': '💻',
    '消费品与零售': '🛍️',
    '时尚与服饰': '👗',
    '服务业': '🏨',
    '农业与食品': '🌾',
    '文化与艺术': '🎨',
    '海事': '⚓'
}


def normalize_url(url):
    """标准化URL，确保有协议前缀"""
    if not url or url == 'nan':
        return ''
    if pd.isna(url):
        return ''
    url = str(url).strip()
    if not url:
        return ''
    if url.startswith('http://') or url.startswith('https://'):
        return url
    return 'https://' + url


def get_category_for_industry(industry_name):
    """获取行业所属的大分类"""
    clean_name = industry_name.strip()
    for category, industries in CATEGORY_MAPPING.items():
        if clean_name in industries:
            return category
    return '其他'


def parse_sheet_data(df, sheet_name):
    """解析单个sheet的数据"""
    # 找到所有包含"序号"的表头行
    header_rows = []
    for idx, row in df.iterrows():
        if str(row.iloc[0]) == '序号':
            header_rows.append(idx)
    
    if len(header_rows) < 2:
        return None
    
    expo_header_row = header_rows[0]
    company_header_row = header_rows[1]
    
    # 提取展会数据
    expo_data = df.iloc[expo_header_row:company_header_row].copy()
    expo_data.columns = expo_data.iloc[0]
    expo_data = expo_data.iloc[1:]
    expo_data = expo_data.dropna(how='all')
    
    # 提取公司数据
    company_data = df.iloc[company_header_row:].copy()
    company_data.columns = company_data.iloc[0]
    company_data = company_data.iloc[1:]
    company_data = company_data.dropna(how='all')
    company_data = company_data[company_data['序号'].notna()]
    
    # 提取展会信息
    expos = []
    for _, row in expo_data.iterrows():
        if pd.notna(row.get('展会名称')):
            expos.append({
                'name': str(row.get('展会名称', '')).replace('\n', ' ').strip(),
                'frequency': str(row.get('届数', '')).strip() if pd.notna(row.get('届数')) else '',
                'date': str(row.get('举办时间', '')).strip() if pd.notna(row.get('举办时间')) else '',
                'location': str(row.get('举办地点', '')).strip() if pd.notna(row.get('举办地点')) else '',
                'scale': str(row.get('展商规模（最近一次参展商数量）', '')).strip() if pd.notna(row.get('展商规模（最近一次参展商数量）')) else '',
                'website': normalize_url(row.get('官网', ''))
            })
    
    # 提取公司信息（包含公众号）
    companies = []
    for _, row in company_data.iterrows():
        if pd.notna(row.get('公司名称')):
            contact = str(row.get('联系方式', '')).strip() if pd.notna(row.get('联系方式')) else ''
            wechat = str(row.get('公众号', '')).strip() if pd.notna(row.get('公众号')) else ''
            companies.append({
                'name': str(row.get('公司名称', '')).replace('\n', ' ').strip(),
                'contact': contact,
                'wechat': wechat
            })
    
    return {'expos': expos, 'companies': companies}


def process_excel_files(file_paths):
    """处理多个Excel文件"""
    all_sheets = {}
    
    for file_path in file_paths:
        if not os.path.exists(file_path):
            print(f"  ⚠️ 文件不存在: {file_path}")
            continue
        
        print(f"📖 读取: {os.path.basename(file_path)}")
        
        try:
            xlsx = pd.ExcelFile(file_path)
            
            for sheet_name in xlsx.sheet_names:
                # 跳过示例sheet
                if sheet_name in ['Sheet1', 'Sheet2', '示例']:
                    continue
                
                df = pd.read_excel(xlsx, sheet_name=sheet_name, header=None)
                clean_name = sheet_name.strip()
                
                if clean_name not in all_sheets:
                    all_sheets[clean_name] = []
                all_sheets[clean_name].append(df)
                
        except Exception as e:
            print(f"  ❌ 错误: {e}")
    
    return all_sheets


def merge_industry_data(all_sheets):
    """合并同一行业的数据（去重）"""
    parsed_industries = {}
    
    for sheet_name, df_list in all_sheets.items():
        for df in df_list:
            data = parse_sheet_data(df, sheet_name)
            if data:
                if sheet_name not in parsed_industries:
                    parsed_industries[sheet_name] = {'expos': [], 'companies': []}
                
                # 合并展会数据（去重）
                existing_expo_names = {e['name'] for e in parsed_industries[sheet_name]['expos']}
                for expo in data['expos']:
                    if expo['name'] not in existing_expo_names:
                        parsed_industries[sheet_name]['expos'].append(expo)
                        existing_expo_names.add(expo['name'])
                
                # 合并公司数据（去重）
                existing_company_names = {c['name'] for c in parsed_industries[sheet_name]['companies']}
                for company in data['companies']:
                    if company['name'] not in existing_company_names:
                        parsed_industries[sheet_name]['companies'].append(company)
                        existing_company_names.add(company['name'])
    
    return parsed_industries


def organize_by_category(parsed_industries):
    """按大行业分类整理数据"""
    categories_data = {}
    
    for industry_name, data in parsed_industries.items():
        category = get_category_for_industry(industry_name)
        
        if category not in categories_data:
            categories_data[category] = {
                'id': category.lower().replace(' ', '_').replace('与', '_'),
                'name': category,
                'icon': CATEGORY_ICONS.get(category, '🏢'),
                'industries': []
            }
        
        categories_data[category]['industries'].append({
            'name': industry_name,
            'expos': data['expos'],
            'companies': data['companies']
        })
    
    # 计算统计信息
    for category, data in categories_data.items():
        total_expos = sum(len(ind['expos']) for ind in data['industries'])
        total_companies = sum(len(ind['companies']) for ind in data['industries'])
        data['expo_count'] = total_expos
        data['company_count'] = total_companies
    
    return categories_data


def convert_excel_to_json(input_paths, output_path=None):
    """转换Excel文件为JSON"""
    
    # 支持单个文件或文件列表
    if isinstance(input_paths, str):
        input_paths = [input_paths]
    
    print(f"📊 开始处理 {len(input_paths)} 个Excel文件\n")
    
    # 处理所有Excel文件
    all_sheets = process_excel_files(input_paths)
    print(f"\n✅ 共收集 {len(all_sheets)} 个行业数据")
    
    # 合并行业数据
    parsed_industries = merge_industry_data(all_sheets)
    print(f"✅ 合并后共 {len(parsed_industries)} 个行业")
    
    # 按大行业分类
    categories_data = organize_by_category(parsed_industries)
    print(f"✅ 整理为 {len(categories_data)} 个大行业\n")
    
    # 创建最终JSON结构
    result = {
        'metadata': {
            'version': '2.0',
            'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'description': '国际展会信息数据 - 按大行业分类',
            'total_categories': len(categories_data),
            'total_industries': sum(len(cat['industries']) for cat in categories_data.values()),
            'total_expos': sum(cat['expo_count'] for cat in categories_data.values()),
            'total_companies': sum(cat['company_count'] for cat in categories_data.values())
        },
        'categories': list(categories_data.values())
    }
    
    # 确定输出路径
    if not output_path:
        output_path = 'exhibition_data.json'
    
    # 保存JSON
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    
    # 打印统计信息
    print("=" * 60)
    print("📈 转换完成!")
    print("=" * 60)
    print(f"📁 输出文件: {output_path}")
    print(f"\n📊 数据统计:")
    print(f"   大行业数量: {result['metadata']['total_categories']}")
    print(f"   细分行业数量: {result['metadata']['total_industries']}")
    print(f"   展会总数: {result['metadata']['total_expos']}")
    print(f"   公司总数: {result['metadata']['total_companies']}")
    
    print(f"\n📋 大行业分布:")
    for category in sorted(result['categories'], key=lambda x: -x['expo_count']):
        print(f"   {category['icon']} {category['name']}: {category['expo_count']}个展会, {category['company_count']}家公司")
    
    return output_path


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        print("\n❌ 错误: 请提供输入Excel文件路径")
        print("\n示例:")
        print("  python convert_excel_to_json.py ./展会数据.xlsx")
        print("  python convert_excel_to_json.py ./file1.xlsx ./file2.xlsx ./output.json")
        sys.exit(1)
    
    # 检查最后一个参数是否是输出路径（以.json结尾）
    if sys.argv[-1].endswith('.json'):
        input_files = sys.argv[1:-1]
        output_file = sys.argv[-1]
    else:
        input_files = sys.argv[1:]
        output_file = None
    
    convert_excel_to_json(input_files, output_file)
