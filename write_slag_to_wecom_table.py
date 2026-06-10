from dotenv import load_dotenv
from openpyxl import load_workbook
from datetime import datetime, timedelta
from collections import defaultdict
import os
import requests
import json
import logging

load_dotenv()

filepath = os.getenv('DataSrc')

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('wework_table_upload.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

def timestamp_to_date_str(timestamp: int) -> str:
    """将时间戳转换为日期字符串"""
    try:
        dt = datetime.fromtimestamp(timestamp / 1000)  # 毫秒时间戳转为秒
        return dt.strftime('%Y-%m-%d %H:%M:%S')
    except Exception as e:
        logger.warning(f"时间戳转换失败: {timestamp}, 错误: {e}")
        return str(timestamp)

def get_row_by_date(start_date: str, end_date=None):
    '''
    根据表格的A列从第4行开始是初始值为'2023/1/1'且按日递增的日期序列
    的特点，定位给定日期的数据在第几行
    params: 
        start_date: 如果要定位的是某一天的数据，只需要传入此参数
        end_date: 如果想要定位某一时间段的数据，需要传入此参数
        上述两个日期的格式均应为"%Y-%m-%d"
    '''
    cell_a4 = datetime(2023, 1, 1, 0, 0)
    start_date = datetime.strptime(start_date, "%Y-%m-%d")
    start_offset = (start_date - cell_a4).days
    
    if end_date is None:
        return [4 + start_offset]
    else:
        end_date = datetime.strptime(end_date, "%Y-%m-%d")
        end_offset = (end_date - cell_a4).days
        return list(range(4 + start_offset, 4 + end_offset + 1))

def process_single_file_batch(location, rows, start_date, end_date):
    """
    批量处理单个文件：一次性读取所需范围内所有数据
    """
    filename = filepath.replace('XX', location)
    logger.info(f"正在处理 {location} 文件: {filename}")
    
    # 打开文件
    wb = load_workbook(filename, read_only=True, data_only=True)
    ws = wb['炉渣入库']
    
    try:
        # 验证日期范围 - 只验证首尾日期
        start_row = rows[0]
        end_row = rows[-1] if len(rows) > 1 else rows[0]
        
        actual_start_date = ws[f'A{start_row}'].value
        if actual_start_date != datetime.strptime(start_date, "%Y-%m-%d"):
            logger.error(f"{location}第{start_row}行的日期值不符合预期，请检查")
            wb.close()
            return {}
            
        if end_date and len(rows) > 1:
            actual_end_date = ws[f'A{end_row}'].value
            expected_end_date = datetime.strptime(end_date, "%Y-%m-%d")
            if actual_end_date != expected_end_date:
                logger.error(f"{location}第{end_row}行的日期值不符合预期，请检查")
                wb.close()
                return {}
    except Exception as e:
        logger.error(f"验证{location}日期时出错: {e}")
        wb.close()
        return {}
    
    # 一次性读取所有需要的数据 - 这是最关键的优化
    loc_data = []
    
    # 使用切片一次性获取所需范围内的数据
    date_range = [ws[f'A{row}'].value for row in rows]
    value_range = [ws[f'P{row}'].value for row in rows]

    fid_date = os.getenv('日期')
    fid_loc = os.getenv('炉渣厂')
    fid_in = os.getenv('进渣吨数')
    
    # 组装数据
    for i, dt in enumerate(date_range):
        if dt is not None:
            timestamp = int(dt.timestamp() * 1000)
            loc_data.append({"values": {fid_date: str(timestamp),
                                fid_loc: location,
                                fid_in: value_range[i]
                                }
                            })
    
    # 关闭文件
    wb.close()
    logger.info(f"{location} 文件处理完成，读取到 {len(loc_data)} 条数据")
    
    return loc_data

def get_data(start_date: str, end_date: str = None):
    '''
    依次读取三厂的炉渣入库表在给定日期或时段的炉渣入库量填入数组
    params: 
        start_date: 如果要读取某一天的数据，只需要传入此参数
        end_date: 如果要读取某一时间段的数据，还需要传入此参数
        上述两个日期的格式均应为"%Y-%m-%d"
    '''
    rows = get_row_by_date(start_date, end_date)
    
    merged_data = []
    
    # 并行处理或顺序处理每个文件
    for location in ['从化', '花都', '南沙']:
        # 处理单个文件 - 一次性读取所需范围内的所有数据
        location_data = process_single_file_batch(location, rows, start_date, end_date)
        
        # 合并数据
        merged_data.extend(location_data)
    
    return merged_data

def write_data_to_wework_table(webhook_url, data_list):
    """
    将defaultdict中的数据写入企业微信智能表格
    
    Args:
        webhook_url (str): 企业微信智能表格webhook地址
        data_dict (defaultdict): 包含时间戳和区域数据的字典
    
    Returns:
        bool: 成功返回True，失败返回False
    """
    
     
    # 构建请求体
    payload = {
        "add_records": data_list
    }
    
  
    # 发送POST请求
    headers = {
        'Content-Type': 'application/json'
    }
    
    try:
        logger.info("正在发送请求到企业微信智能表格API...")
        response = requests.post(webhook_url, headers=headers, data=json.dumps(payload, ensure_ascii=False).encode('utf-8'))
        
        logger.info(f"HTTP响应状态码: {response.status_code}")
        
        if response.status_code == 200:
            try:
                result = response.json()
                logger.debug(f"API响应内容: {json.dumps(result, ensure_ascii=False, indent=2)}")
                
                if result.get('errcode') == 0:
                    logger.info(f"成功写入 {len(data_list)} 条记录到智能表格")
                    logger.info(f"响应详情: {result}")
                    return True
                else:
                    error_msg = result.get('errmsg', '未知错误')
                    error_code = result.get('errcode', '未知错误码')
                    logger.error(f"API返回错误 - 错误码: {error_code}, 错误信息: {error_msg}")
                    return False
            except json.JSONDecodeError:
                logger.error(f"响应不是有效的JSON格式: {response.text}")
                return False
        else:
            logger.error(f"HTTP请求失败，状态码: {response.status_code}")
            logger.error(f"响应内容: {response.text}")
            return False
            
    except requests.exceptions.Timeout:
        logger.error("请求超时")
        return False
    except requests.exceptions.ConnectionError:
        logger.error("连接错误，请检查网络和URL")
        return False
    except requests.exceptions.RequestException as e:
        logger.error(f"请求异常: {e}")
        return False
    except Exception as e:
        logger.error(f"发生未知错误: {e}")
        return False

def validate_data_format(data_dict):
    """
    验证数据格式是否正确
    
    Args:
        data_dict (defaultdict): 待验证的数据字典
    
    Returns:
        bool: 数据格式正确返回True，否则返回False
    """
    required_areas = ['从化', '花都', '南沙']
    
    for timestamp, area_data in data_dict.items():
        # 验证时间戳格式
        if not isinstance(timestamp, (int, float)):
            logger.error(f"无效的时间戳格式: {timestamp} (类型: {type(timestamp)})")
            return False
        
        # 验证区域数据格式
        if not isinstance(area_data, dict):
            logger.error(f"区域数据格式错误: {area_data} (类型: {type(area_data)})")
            return False
        
        # 验证必需的区域是否存在
        for area in required_areas:
            if area not in area_data:
                logger.error(f"缺少必需的区域数据: {area}，时间戳: {timestamp}")
                return False
            
            # 验证数值格式
            value = area_data[area]
            if not isinstance(value, (int, float)):
                logger.error(f"区域 {area} 的数值格式错误: {value} (类型: {type(value)})，时间戳: {timestamp}")
                return False
    
    logger.info("数据格式验证通过")
    return True

if __name__ == "__main__":
    from datetime import timedelta
    yesterday = datetime.now() - timedelta(days=1)
    yesterday = datetime.strftime(yesterday, '%Y-%m-%d')
    write_data_to_wework_table(os.getenv('InboundSlag'), 
                                         get_data(yesterday))

