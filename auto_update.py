#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国际展会信息网站 - 自动更新脚本
==============================
使用方法:
    python auto_update.py <新的Excel文件路径>

功能:
    1. 读取新的Excel文件
    2. 合并到现有数据
    3. 更新 exhibition_data.json
    4. 输出更新统计
"""

import pandas as pd
import json
import sys
import os
from datetime import datetime

# 大行业分类映射
CATEGORY_MAPPING = {
    '重工业与机械制造': ['机械', '工业机械', '机床', '机床展', '金属', '五金', '焊接切割', '矿业', '工业', '工业自动化与机器人展会', '包装机械展', '印刷机械展'],
    '建筑与建材': ['建材', '石材', '暖通', '照明', '家具', '家居', '木业', '林业', '公共工程'],
    '能源与电力': ['能源', '电力', '环保'],
    '化工与材料': ['化工', '精细化工', '塑料橡胶', '涂料', '纸业'],
    '包装与印刷': ['包装', '印刷', '包装与印刷类', '印刷机械展', '包装机械展'],
    '电子与科技': ['消费电子', '电子元器件', '智能硬件', '计算机', '软件', '通讯', '无人机', '航空航天'],
    '消费品与零售': ['消费品', '礼品', '办公用品', '家电', '宠物用品', '钓具', '殡葬品'],
    '时尚与服饰': ['服饰', '鞋革', '珠宝首饰'],
    '服务业': ['旅游', '酒店', '物流运输', '安防', '安全', '质量', '教育', '广告', '媒体'],
    '农业与食品': ['农业'],
    '文化与艺术': ['艺术', '设计', '图书', '历史'],
    '海事': ['海事']
}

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
    """标准化URL"""
    if not url or url == 'nan' or pd.isna(url):
        return ''
    url = str(url).strip()
    if not url:
        return ''
    if url.startswith('http://') or url.startswith('https://'):
        return url
    return 'https://' + url


def get_category_for_industry(industry_name):
    """获取行业所属大分类"""
    clean_name = industry_name.strip()
    for category, industries in CATEGORY_MAPPING.items():
        if clean_name in industries:
            return category
    return '其他'


def parse_sheet_data(df):
    """解析sheet数据"""
    header_rows = []
    for idx, row in df.iterrows():
        if str(row.iloc[0]) == '序号':
            header_rows.append(idx)
    
    if len(header_rows) < 2:
        return None
    
    expo_header_row = header_rows[0]
    company_header_row = header_rows[1]
    
    # 展会数据
    expo_data = df.iloc[expo_header_row:company_header_row].copy()
    expo_data.columns = expo_data.iloc[0]
    expo_data = expo_data.iloc[1:]
    expo_data = expo_data.dropna(how='all')
    
    # 公司数据
    company_data = df.iloc[company_header_row:].copy()
    company_data.columns = company_data.iloc[0]
    company_data = company_data.iloc[1:]
    company_data = company_data.dropna(how='all')
    company_data = company_data[company_data['序号'].notna()]
    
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


def load_existing_data():
    """加载现有JSON数据"""
    json_path = 'exhibition_data.json'
    if os.path.exists(json_path):
        with open(json_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {'categories': []}


def merge_data(existing_data, new_industries):
    """合并新旧数据"""
    # 构建现有数据的行业映射
    existing_industries = {}
    for category in existing_data.get('categories', []):
        for industry in category.get('industries', []):
            name = industry['name']
            if name not in existing_industries:
                existing_industries[name] = {'expos': [], 'companies': []}
            existing_industries[name]['expos'].extend(industry.get('expos', []))
            existing_industries[name]['companies'].extend(industry.get('companies', []))
    
    # 合并新数据
    for name, data in new_industries.items():
        if name not in existing_industries:
            existing_industries[name] = {'expos': [], 'companies': []}
        
        # 展会去重合并
        existing_expo_names = {e['name'] for e in existing_industries[name]['expos']}
        for expo in data['expos']:
            if expo['name'] not in existing_expo_names:
                existing_industries[name]['expos'].append(expo)
                existing_expo_names.add(expo['name'])
        
        # 公司去重合并
        existing_company_names = {c['name'] for c in existing_industries[name]['companies']}
        for company in data['companies']:
            if company['name'] not in existing_company_names:
                existing_industries[name]['companies'].append(company)
                existing_company_names.add(company['name'])
    
    return existing_industries


def organize_by_category(industries):
    """按大行业分类"""
    categories_data = {}
    
    for industry_name, data in industries.items():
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
    
    for category, data in categories_data.items():
        data['expo_count'] = sum(len(ind['expos']) for ind in data['industries'])
        data['company_count'] = sum(len(ind['companies']) for ind in data['industries'])
    
    return categories_data


def update_json(excel_path):
    """主更新函数"""
    print(f"📖 读取Excel文件: {excel_path}")
    
    # 解析新Excel
    xlsx = pd.ExcelFile(excel_path)
    new_industries = {}
    
    for sheet_name in xlsx.sheet_names:
        if sheet_name in ['Sheet1', 'Sheet2', '示例']:
            continue
        
        df = pd.read_excel(xlsx, sheet_name=sheet_name, header=None)
        data = parse_sheet_data(df)
        
        if data:
            clean_name = sheet_name.strip()
            if clean_name not in new_industries:
                new_industries[clean_name] = {'expos': [], 'companies': []}
            new_industries[clean_name]['expos'].extend(data['expos'])
            new_industries[clean_name]['companies'].extend(data['companies'])
            print(f"  ✅ {clean_name}: {len(data['expos'])}个展会, {len(data['companies'])}家公司")
    
    # 加载并合并现有数据
    print("\n🔄 合并现有数据...")
    existing_data = load_existing_data()
    merged_industries = merge_data(existing_data, new_industries)
    
    # 重新分类
    categories_data = organize_by_category(merged_industries)
    
    # 生成新JSON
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
    
    # 保存
    with open('exhibition_data.json', 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    
    # 输出统计
    print("\n" + "="*60)
    print("✅ 更新完成!")
    print("="*60)
    print(f"📊 数据统计:")
    print(f"   大行业: {result['metadata']['total_categories']}")
    print(f"   细分行业: {result['metadata']['total_industries']}")
    print(f"   展会: {result['metadata']['total_expos']}")
    print(f"   公司: {result['metadata']['total_companies']}")
    
    return result


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("❌ 请提供Excel文件路径")
        print("用法: python auto_update.py <新的Excel文件>")
        sys.exit(1)
    
    update_json(sys.argv[1])
