#!/usr/bin/env python3
"""
重点用户职务信息巡检脚本
根据Excel表格中的网址爬取职务信息并与现有数据进行比对
"""

import pandas as pd
import requests
from bs4 import BeautifulSoup
import re
import time
import sys
from urllib.parse import urlparse
from typing import Optional, Tuple

# 请求配置
HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
    'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
}

# 重试配置
MAX_RETRIES = 3
RETRY_DELAY = 2


def normalize_name(name: str) -> str:
    """标准化姓名，去除空格"""
    return name.replace(' ', '').replace('\u3000', '').strip()


def normalize_position(position: str) -> str:
    """
    标准化职务信息用于比对
    - 去除括号及括号内内容
    - 去除"广东"前缀
    - 去除多余空格
    """
    if pd.isna(position) or not position:
        return ""
    
    position = str(position).strip()
    
    # 去除括号及括号内内容
    position = re.sub(r'[（(][^）)]*[）)]', '', position)
    
    # 去除"广东"前缀（仅在开头）
    position = re.sub(r'^广东', '', position)
    
    # 去除多余空格和特殊字符
    position = re.sub(r'\s+', '', position)
    position = re.sub(r'[\u3000]', '', position)
    
    return position.strip()


def is_valid_url(url: str) -> bool:
    """检查URL是否有效"""
    if not url or url == 'nan':
        return False
    # 检查是否包含常见的非URL文本
    invalid_keywords = ['无官网', '管理员确认', '待确认', '参考来源']
    for keyword in invalid_keywords:
        if keyword in url:
            return False
    # 检查是否以http开头
    if not url.startswith(('http://', 'https://')):
        return False
    return True


def fetch_url(url: str) -> Optional[str]:
    """获取网页内容，带重试机制"""
    for attempt in range(MAX_RETRIES):
        try:
            response = requests.get(url, headers=HEADERS, timeout=30, allow_redirects=True)
            response.encoding = 'utf-8'
            if response.status_code == 200:
                return response.text
            else:
                print(f"  HTTP {response.status_code}, 重试 {attempt + 1}/{MAX_RETRIES}")
        except Exception as e:
            print(f"  请求失败: {e}, 重试 {attempt + 1}/{MAX_RETRIES}")
        
        if attempt < MAX_RETRIES - 1:
            time.sleep(RETRY_DELAY)
    
    return None


def clean_position_text(text: str) -> str:
    """清理职务文本，去除干扰信息"""
    # 去除网站后缀
    text = re.sub(r'-广东人大网.*$', '', text)
    text = re.sub(r'-广东省人民政府.*$', '', text)
    text = re.sub(r'-广东政协网.*$', '', text)
    text = re.sub(r'广东省人民政府门户网站.*$', '', text)
    
    # 去除多余标点
    text = re.sub(r'^[，,、\s]+', '', text)
    text = re.sub(r'[，,。\s]+$', '', text)
    
    return text.strip()


def extract_position_from_gdpc(html: str, target_name: str) -> Optional[str]:
    """
    从广东人大网站(www.gdpc.gov.cn)提取职务信息
    策略：查找包含"现任"关键词的句子，提取职务部分
    """
    soup = BeautifulSoup(html, 'html.parser')
    
    # 移除脚本、样式、导航等非内容元素
    for elem in soup(["script", "style", "nav", "footer", "header", ".breadcrumb", ".nav", ".menu"]):
        elem.decompose()
    
    # 获取正文文本
    full_text = soup.get_text(separator='\n')
    lines = [line.strip() for line in full_text.split('\n') if line.strip()]
    
    normalized_target = normalize_name(target_name)
    
    # 策略1：查找包含"现任"和姓名的行
    for line in lines:
        if len(line) > 200:
            continue
        
        # 检查是否包含姓名和"现任"
        if normalized_target in normalize_name(line) and '现任' in line:
            # 提取"现任"后的内容（允许包含逗号的完整职务）
            match = re.search(r'现任[：:\s]*([^。]{5,100})', line)
            if match:
                position = match.group(1).strip()
                position = clean_position_text(position)
                if 5 < len(position) < 100:
                    return position
    
    # 策略2：查找包含姓名的行，提取可能的职务
    position_keywords = ['主任', '副主任', '书记', '副书记', '省长', '副省长', 
                        '主席', '副主席', '部长', '副部长', '厅长', '局长', '组长', '成员', '党组成员']
    
    for line in lines:
        if len(line) > 150:
            continue
        
        normalized_line = normalize_name(line)
        if normalized_target in normalized_line:
            # 清理行内容
            cleaned = line.replace(target_name, '').strip()
            cleaned = re.sub(r'^[，,、\s：:]+', '', cleaned)
            cleaned = re.sub(r'[，,。\s]+$', '', cleaned)
            cleaned = clean_position_text(cleaned)
            
            # 检查是否包含职务关键词
            for keyword in position_keywords:
                if keyword in cleaned and 5 < len(cleaned) < 80:
                    return cleaned
    
    return None


def extract_position_from_gdszx(html: str, target_name: str) -> Optional[str]:
    """
    从省政协委员会网站(www.gdszx.gov.cn)提取职务信息
    策略：查找"个人简历"或"现任"后的内容
    """
    soup = BeautifulSoup(html, 'html.parser')
    
    # 移除非内容元素
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    
    # 策略1：查找"现任"关键词（允许包含逗号的完整职务描述）
    current_patterns = [
        r'现任[：:\s]*([^。\n]{5,100})',  # 提取到句号或换行，允许逗号
        r'现任职务[：:\s]*([^。\n]{5,100})',
    ]
    
    for pattern in current_patterns:
        match = re.search(pattern, full_text)
        if match:
            position = match.group(1).strip()
            position = clean_position_text(position)
            if 5 < len(position) < 80:
                return position
    
    # 策略2：查找包含姓名的行
    lines = [line.strip() for line in full_text.split('\n') if line.strip()]
    normalized_target = normalize_name(target_name)
    position_keywords = ['主席', '副主席', '秘书长', '常委', '委员', '主任', '副主任']
    
    for line in lines:
        if len(line) > 150:
            continue
        
        normalized_line = normalize_name(line)
        if normalized_target in normalized_line:
            cleaned = clean_position_text(line.replace(target_name, ''))
            cleaned = re.sub(r'^[，,、\s：:]+', '', cleaned)
            for keyword in position_keywords:
                if keyword in cleaned and 5 < len(cleaned) < 80:
                    return cleaned
    
    return None


def extract_position_from_gd_gov(html: str, target_name: str) -> Optional[str]:
    """
    从省人民政府网站(www.gd.gov.cn)提取职务信息
    策略：查找"现任"关键词后的内容
    """
    soup = BeautifulSoup(html, 'html.parser')
    
    # 移除非内容元素
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    
    # 策略1：查找"现任"关键词
    current_patterns = [
        r'现任[：:\s]*([^。]{5,100})',
        r'现任职务[：:\s]*([^。]{5,100})',
    ]
    
    for pattern in current_patterns:
        match = re.search(pattern, full_text)
        if match:
            position = match.group(1).strip()
            # 清理性别前缀
            position = re.sub(r'^(男|女)\s*[，,]?\s*', '', position)
            position = clean_position_text(position)
            if 5 < len(position) < 100:
                return position
    
    # 策略2：查找包含姓名的行
    lines = [line.strip() for line in full_text.split('\n') if line.strip()]
    normalized_target = normalize_name(target_name)
    position_keywords = ['省长', '副省长', '秘书长', '副秘书长', '厅长', '局长', '主任', '副主任']
    
    for line in lines:
        if len(line) > 200:
            continue
        
        normalized_line = normalize_name(line)
        if normalized_target in normalized_line:
            cleaned = line.replace(target_name, '')
            # 清理性别前缀
            cleaned = re.sub(r'^(男|女)\s*[，,]?\s*', '', cleaned)
            cleaned = re.sub(r'^[，,、\s：:]+', '', cleaned)
            cleaned = clean_position_text(cleaned)
            
            for keyword in position_keywords:
                if keyword in cleaned and 5 < len(cleaned) < 100:
                    return cleaned
    
    return None


def extract_position_from_gdtzb(html: str, target_name: str) -> Optional[str]:
    """
    从省委统战部网站(www.gdtzb.gov.cn)提取职务信息
    """
    soup = BeautifulSoup(html, 'html.parser')
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    
    # 查找包含"现任"或职务描述的段落
    patterns = [
        r'现任[：:\s]*([^。\n]{5,80})',
        r'([^。\n]{2,20}部长[^。\n]{0,30})',
        r'([^。\n]{2,20}书记[^。\n]{0,30})',
    ]
    
    for pattern in patterns:
        match = re.search(pattern, full_text)
        if match:
            position = match.group(1).strip()
            position = clean_position_text(position)
            if 5 < len(position) < 80 and any(kw in position for kw in ['部长', '书记', '主任', '局长']):
                return position
    
    return None


def extract_position_from_edu_gd(html: str, target_name: str) -> Optional[str]:
    """
    从省教育厅网站(edu.gd.gov.cn)提取职务信息
    """
    soup = BeautifulSoup(html, 'html.parser')
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    lines = [line.strip() for line in full_text.split('\n') if line.strip()]
    
    normalized_target = normalize_name(target_name)
    
    for line in lines:
        if len(line) > 150:
            continue
        normalized_line = normalize_name(line)
        if normalized_target in normalized_line:
            # 尝试多种模式
            patterns = [
                r'([^：:]+)[：:]\s*' + re.escape(target_name),
                r'职务[：:]\s*([^\n]{2,40})',
            ]
            for pattern in patterns:
                match = re.search(pattern, line)
                if match:
                    position = match.group(1).strip()
                    if 5 < len(position) < 60:
                        return clean_position_text(position)
    
    return None


def extract_position_from_gz_gov(html: str, target_name: str) -> Optional[str]:
    """
    从广州市政府网站(www.gz.gov.cn)提取职务信息
    """
    soup = BeautifulSoup(html, 'html.parser')
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    
    # 广州市政府网站通常在简历开头有职务描述
    patterns = [
        r'现任[：:\s]*([^。]{5,80})',
        r'([^，,。]{2,30}市长[^，,。]{0,20})',
        r'([^，,。]{2,30}书记[^，,。]{0,20})',
    ]
    
    for pattern in patterns:
        match = re.search(pattern, full_text)
        if match:
            position = match.group(1).strip()
            position = clean_position_text(position)
            if 5 < len(position) < 80:
                return position
    
    return None


def extract_position_from_sz_gov(html: str, target_name: str) -> Optional[str]:
    """
    从深圳市政府网站(www.sz.gov.cn)提取职务信息
    """
    soup = BeautifulSoup(html, 'html.parser')
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    
    # 深圳市政府网站格式
    patterns = [
        r'现任[：:\s]*([^。]{5,80})',
        r'([^。]{2,30}市长[^。]{0,30})',
        r'([^。]{2,30}书记[^。]{0,30})',
    ]
    
    for pattern in patterns:
        match = re.search(pattern, full_text)
        if match:
            position = match.group(1).strip()
            position = clean_position_text(position)
            if 5 < len(position) < 80:
                return position
    
    return None


def extract_position_generic(html: str, target_name: str) -> Optional[str]:
    """
    通用职务信息提取方法
    """
    soup = BeautifulSoup(html, 'html.parser')
    
    # 移除非内容元素
    for elem in soup(["script", "style", "nav", "footer", "header"]):
        elem.decompose()
    
    full_text = soup.get_text(separator='\n')
    lines = [line.strip() for line in full_text.split('\n') if line.strip()]
    
    normalized_target = normalize_name(target_name)
    position_keywords = ['主任', '副主任', '书记', '副书记', '省长', '副省长', 
                        '主席', '副主席', '部长', '副部长', '厅长', '局长', 
                        '组长', '成员', '秘书长', '副秘书长', '常委', '委员']
    
    for line in lines:
        if len(line) > 200:
            continue
        
        normalized_line = normalize_name(line)
        
        # 检查是否包含目标姓名
        if normalized_target in normalized_line:
            # 尝试提取职务
            # 模式1: 职务：姓名
            match = re.search(r'([^：:]+)[：:]\s*' + re.escape(target_name), line)
            if match:
                position = match.group(1).strip()
                if 5 < len(position) < 60:
                    return clean_position_text(position)
            
            # 模式2: 姓名 职务 或 姓名，职务
            match = re.search(re.escape(target_name) + r'[，,、\s]+([^，,。\n]{5,60})', line)
            if match:
                position = match.group(1).strip()
                if any(kw in position for kw in position_keywords):
                    return clean_position_text(position)
            
            # 模式3: 查找包含职务关键词的片段
            cleaned = clean_position_text(line.replace(target_name, ''))
            cleaned = re.sub(r'^[，,、\s：:]+', '', cleaned)
            for keyword in position_keywords:
                if keyword in cleaned and 5 < len(cleaned) < 80:
                    return cleaned
    
    return None


def extract_position(html: str, url: str, target_name: str) -> Optional[str]:
    """
    根据URL域名选择合适的提取方法
    """
    domain = urlparse(url).netloc.lower()
    
    if 'gdpc.gov.cn' in domain:
        return extract_position_from_gdpc(html, target_name)
    elif 'gdszx.gov.cn' in domain:
        return extract_position_from_gdszx(html, target_name)
    elif 'gd.gov.cn' in domain:
        return extract_position_from_gd_gov(html, target_name)
    elif 'gdtzb.gov.cn' in domain:
        return extract_position_from_gdtzb(html, target_name)
    elif 'edu.gd.gov.cn' in domain:
        return extract_position_from_edu_gd(html, target_name)
    elif 'gz.gov.cn' in domain:
        return extract_position_from_gz_gov(html, target_name)
    elif 'sz.gov.cn' in domain:
        return extract_position_from_sz_gov(html, target_name)
    else:
        return extract_position_generic(html, target_name)


def compare_positions(expected: str, actual: str) -> str:
    """
    比对两个职务信息是否一致
    返回: "一致" 或 "不一致"
    """
    norm_expected = normalize_position(expected)
    norm_actual = normalize_position(actual)
    
    if not norm_expected or not norm_actual:
        return "不一致"
    
    # 完全匹配
    if norm_expected == norm_actual:
        return "一致"
    
    # 互相包含
    if norm_expected in norm_actual or norm_actual in norm_expected:
        return "一致"
    
    return "不一致"


def process_excel(file_path: str, output_path: str = None, save_interval: int = 10):
    """
    处理Excel文件，进行职务信息巡检
    save_interval: 每处理多少条记录保存一次中间结果
    """
    print(f"读取Excel文件: {file_path}")
    df = pd.read_excel(file_path)
    
    # 确保输出列存在（先转换为字符串类型）
    if '职务信息巡检结果' not in df.columns:
        df['职务信息巡检结果'] = ''
    else:
        df['职务信息巡检结果'] = df['职务信息巡检结果'].astype(str)
    
    if '爬取职务信息' not in df.columns:
        df['爬取职务信息'] = ''
    else:
        df['爬取职务信息'] = df['爬取职务信息'].astype(str)
    
    total = len(df)
    processed = 0
    skipped = 0
    match_count = 0
    mismatch_count = 0
    
    # 确定输出路径
    if output_path is None:
        import datetime
        timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        base_name = file_path.rsplit('.', 1)[0]
        output_path = f"{base_name}_巡检结果_{timestamp}.xlsx"
    
    print(f"共 {total} 条记录，开始处理...\n")
    print(f"中间结果将每 {save_interval} 条保存一次\n")
    
    for idx, row in df.iterrows():
        name = row['姓名']
        org_path = str(row['所在组织机构路径']) if pd.notna(row['所在组织机构路径']) else ''
        expected_position = str(row['网上公开职务信息']) if pd.notna(row['网上公开职务信息']) else ''
        url = str(row['参考网址（无官网注明与管理员确认）']) if pd.notna(row['参考网址（无官网注明与管理员确认）']) else ''
        
        print(f"[{idx + 1}/{total}] 处理: {name}")
        
        # 检查是否需要跳过
        if org_path == '暂无粤政易账号':
            df.at[idx, '职务信息巡检结果'] = '无帐号'
            df.at[idx, '爬取职务信息'] = ''
            print(f"  → 跳过: 暂无粤政易账号")
            skipped += 1
            continue
        
        if not is_valid_url(url):
            df.at[idx, '职务信息巡检结果'] = '无网址'
            df.at[idx, '爬取职务信息'] = ''
            print(f"  → 跳过: 无效参考网址")
            skipped += 1
            continue
        
        # 爬取网页
        print(f"  正在访问: {url}")
        html = fetch_url(url)
        
        if html is None:
            df.at[idx, '职务信息巡检结果'] = '无网址'
            df.at[idx, '爬取职务信息'] = '访问失败'
            print(f"  → 访问失败")
            continue
        
        # 提取职务信息
        extracted_position = extract_position(html, url, name)
        
        if extracted_position:
            df.at[idx, '爬取职务信息'] = extracted_position
            
            # 比对职务信息
            if expected_position:
                result = compare_positions(expected_position, extracted_position)
                df.at[idx, '职务信息巡检结果'] = result
                if result == '一致':
                    match_count += 1
                else:
                    mismatch_count += 1
                print(f"  → 期望: {expected_position}")
                print(f"  → 实际: {extracted_position}")
                print(f"  → 结果: {result}")
            else:
                df.at[idx, '职务信息巡检结果'] = '不一致'
                mismatch_count += 1
                print(f"  → 无期望职务信息，记录爬取结果: {extracted_position}")
        else:
            df.at[idx, '爬取职务信息'] = '未提取到职务信息'
            df.at[idx, '职务信息巡检结果'] = '不一致'
            mismatch_count += 1
            print(f"  → 未能从网页提取职务信息")
        
        processed += 1
        
        # 定期保存中间结果
        if (idx + 1) % save_interval == 0:
            df.to_excel(output_path, index=False)
            print(f"  [自动保存] 已处理 {idx + 1}/{total} 条记录")
        
        # 添加延迟，避免请求过快
        time.sleep(1)
    
    print(f"\n{'='*50}")
    print(f"巡检完成!")
    print(f"  总记录数: {total}")
    print(f"  已处理: {processed}")
    print(f"  已跳过: {skipped}")
    print(f"  一致: {match_count}")
    print(f"  不一致: {mismatch_count}")
    print(f"{'='*50}")
    
    # 保存最终结果
    df.to_excel(output_path, index=False)
    print(f"\n结果已保存至: {output_path}")
    
    return output_path


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("用法: python3 inspector.py <excel文件路径> [输出文件路径]")
        print("示例: python3 inspector.py /path/to/用户职务巡检记录.xlsx")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    process_excel(input_file, output_file)
