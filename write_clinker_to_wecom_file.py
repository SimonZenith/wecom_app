from dotenv import load_dotenv
from openpyxl import load_workbook
from datetime import datetime
from typing import Generator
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

#%%
def timestamp_to_date_str(timestamp: int) -> str:
    """将时间戳转换为日期字符串"""
    try:
        dt = datetime.fromtimestamp(timestamp / 1000)  # 毫秒时间戳转为秒
        return dt.strftime('%Y-%m-%d %H:%M:%S')
    except Exception as e:
        logger.warning(f"时间戳转换失败: {timestamp}, 错误: {e}")
        return str(timestamp)

#%%
def get_row_by_date(start_date: str, end_date=None) -> list[str]:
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
    if not end_date:
        return [4 + start_offset]
    else:
        end_date = datetime.strptime(end_date, "%Y-%m-%d")
        end_offset = (end_date - cell_a4).days
        return list(
                    range(4 + start_offset, 
                          4 + end_offset + 1)
                    ), start_date, end_date


#%%
def get_sheets() -> Generator[dict, None, None]:
    '''
    读取3个厂的每日报送表，将炉渣表选出准备下一步处理
    '''

    for loc in ['从化', '花都', '南沙']:
        filename = filepath.replace('XX', loc)
        wb = load_workbook(filename, read_only=True, data_only=True)
        yield {'Loc': loc, 
               'Data': wb['炉渣入库']}
        wb.close()
    

#%%
def get_data(start_date:str, end_date:str=None) -> list[dict]:
    '''
    依次读取三厂的炉渣入库表在给定日期或时段的炉渣入库量填入数组
        params: 
        start_date: 如果要读取某一天的数据，只需要传入此参数
        end_date: 如果要读取某一时间段的数据，还需要传入此参数
        上述两个日期的格式均应为"%Y-%m-%d"
    '''

    rows, sdate, edate = get_row_by_date(start_date, end_date)
    merged_data = defaultdict(dict)
    sheets = get_sheets() 
    #如果直接在while语句中next(get_sheets())每次循环都调用get_sheets()
    while sheet:=next(sheets, None): #必须设置默认值，防止StopIteration
        ws = sheet['Data']
        try:
            assert sdate == ws[f'A{rows[0]}'].value
            if end_date:
                assert edate == ws[f'A{rows[-1]}'].value
        except AssertionError:
            logger.error(f"{sheet['Loc']}第{rows[0]}至第{rows[-1]}行的日期值",
                  "不符合预期，请检查")
            return
        for row in rows:
            #将日期转换成unix timestamp
            dt = ws[f'A{row}'].value
            timestamp = int(dt.timestamp() * 1000)
            merged_data[timestamp][sheet['Loc']] = ws[f'P{row}'].value
    
    return merged_data


# %%
def write_data_to_wework_table(webhook_url, data_dict):
    """
    将defaultdict中的数据写入企业微信智能表格
    
    Args:
        webhook_url (str): 企业微信智能表格webhook地址
        data_dict (defaultdict): 包含时间戳和区域数据的字典
    
    Returns:
        bool: 成功返回True，失败返回False
    """
    
    logger.info(f"开始处理数据，共 {len(data_dict)} 条记录")
    
    # 准备请求数据
    records = []
    
    for timestamp, area_data in data_dict.items():
        date_str = timestamp_to_date_str(timestamp)
        logger.debug(f"处理记录: 时间戳={timestamp}, 日期={date_str}, 数据={area_data}")
        
        record = {
            "values": {
                os.getenv('日期'): str(timestamp),  # 日期字段ID
                os.getenv('从化'): area_data['从化'],  # 从化字段ID
                os.getenv('花都'): area_data['花都'],  # 花都字段ID
                os.getenv('南沙'): area_data['南沙']   # 南沙字段ID
            }
        }
        records.append(record)
    
    # 构建请求体
    payload = {
        "add_records": records
    }
    
    logger.info(f"构建请求体完成，包含 {len(records)} 条记录")
    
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
                    logger.info(f"成功写入 {len(records)} 条记录到智能表格")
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


#%%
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