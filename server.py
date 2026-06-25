from __future__ import annotations

import csv
import email
import email.policy
import io
import json
import mimetypes
import re
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parent
SCHOOL_CITY_MAP_FILE = ROOT / "data" / "school_city_map.csv"
ROOM_SIZE_DEFAULT = 4
HOME_SCHOOL_NAMES = ["浙江工商大学", "浙商大"]
LOCAL_ORIGIN_KEYWORDS = ["浙江", "杭州"]
CITY_NAME_HINTS = [
    "北京", "上海", "天津", "重庆",
    "杭州", "宁波", "温州", "金华", "绍兴", "嘉兴", "湖州", "台州", "丽水", "舟山", "衢州",
    "南京", "苏州", "无锡", "常州", "南通", "扬州", "徐州", "镇江",
    "合肥", "芜湖", "蚌埠", "马鞍山", "黄山",
    "福州", "厦门", "泉州", "漳州", "莆田", "龙岩",
    "南昌", "赣州", "九江", "景德镇", "吉安",
    "济南", "青岛", "烟台", "威海", "潍坊", "淄博", "临沂", "济宁", "聊城", "曲阜", "泰安",
    "郑州", "洛阳", "开封", "新乡", "焦作", "信阳", "南阳", "安阳", "许昌", "商丘", "周口", "平顶山", "驻马店",
    "武汉", "宜昌", "襄阳", "荆州", "黄石", "十堰",
    "长沙", "湘潭", "衡阳", "株洲", "吉首",
    "广州", "深圳", "珠海", "佛山", "东莞", "汕头", "湛江", "江门",
    "南宁", "桂林", "柳州", "北海", "钦州", "百色", "河池", "玉林", "梧州", "贺州", "崇左", "来宾",
    "海口", "三亚",
    "成都", "绵阳", "泸州", "南充", "雅安", "乐山",
    "贵阳", "遵义",
    "昆明", "大理",
    "西安", "咸阳", "宝鸡",
    "兰州", "西宁", "银川", "乌鲁木齐", "石河子", "拉萨", "呼和浩特", "包头",
    "太原", "大同", "晋中", "石家庄", "保定", "唐山", "秦皇岛", "邯郸",
    "沈阳", "大连", "鞍山", "阜新", "长春", "吉林", "延吉", "哈尔滨", "齐齐哈尔", "大庆",
]
SCHOOL_CITY_HINTS = {
    "浙江工商大学": "杭州",
    "浙商大": "杭州",
    "浙江大学": "杭州",
    "浙江工业大学": "杭州",
    "浙江理工大学": "杭州",
    "杭州电子科技大学": "杭州",
    "杭州师范大学": "杭州",
    "浙江财经大学": "杭州",
    "浙江农林大学": "杭州",
    "中国计量大学": "杭州",
    "浙江传媒学院": "杭州",
    "浙江外国语学院": "杭州",
    "浙江警察学院": "杭州",
    "浙江音乐学院": "杭州",
    "浙江树人学院": "杭州",
    "浙大城市学院": "杭州",
    "杭州医学院": "杭州",
    "杭州电子科技大学信息工程学院": "杭州",
    "浙江科技大学": "杭州",
    "浙江科技学院": "杭州",
    "宁波大学": "宁波",
    "浙江万里学院": "宁波",
    "宁波工程学院": "宁波",
    "浙大宁波理工学院": "宁波",
    "宁波财经学院": "宁波",
    "宁波诺丁汉大学": "宁波",
    "温州大学": "温州",
    "温州医科大学": "温州",
    "温州理工学院": "温州",
    "温州商学院": "温州",
    "浙江师范大学": "金华",
    "上海财经大学浙江学院": "金华",
    "浙江海洋大学": "舟山",
    "湖州师范学院": "湖州",
    "湖州学院": "湖州",
    "嘉兴大学": "嘉兴",
    "嘉兴南湖学院": "嘉兴",
    "绍兴文理学院": "绍兴",
    "浙江越秀外国语学院": "绍兴",
    "台州学院": "台州",
    "丽水学院": "丽水",
    "衢州学院": "衢州",
    "清华大学": "北京",
    "北京大学": "北京",
    "中国人民大学": "北京",
    "北京师范大学": "北京",
    "北京理工大学": "北京",
    "北京航空航天大学": "北京",
    "对外经济贸易大学": "北京",
    "中央财经大学": "北京",
    "复旦大学": "上海",
    "上海交通大学": "上海",
    "同济大学": "上海",
    "华东师范大学": "上海",
    "上海财经大学": "上海",
    "南京大学": "南京",
    "东南大学": "南京",
    "河海大学": "南京",
    "南京师范大学": "南京",
    "苏州大学": "苏州",
    "厦门大学": "厦门",
    "福州大学": "福州",
    "山东大学": "济南",
    "中国海洋大学": "青岛",
    "中国石油大学华东": "青岛",
    "郑州大学": "郑州",
    "河南科技大学": "洛阳",
    "河南大学": "开封",
    "河南理工大学": "焦作",
    "河南师范大学": "新乡",
    "河南农业大学": "郑州",
    "河南工业大学": "郑州",
    "河南财经政法大学": "郑州",
    "河南中医药大学": "郑州",
    "华北水利水电大学": "郑州",
    "郑州轻工业大学": "郑州",
    "信阳师范大学": "信阳",
    "武汉大学": "武汉",
    "华中科技大学": "武汉",
    "中南财经政法大学": "武汉",
    "武汉理工大学": "武汉",
    "湖南大学": "长沙",
    "中南大学": "长沙",
    "湘潭大学": "湘潭",
    "中山大学": "广州",
    "华南理工大学": "广州",
    "暨南大学": "广州",
    "深圳大学": "深圳",
    "广西大学": "南宁",
    "海南大学": "海口",
    "四川大学": "成都",
    "电子科技大学": "成都",
    "西南财经大学": "成都",
    "重庆大学": "重庆",
    "西南大学": "重庆",
    "贵州大学": "贵阳",
    "云南大学": "昆明",
    "西安交通大学": "西安",
    "西北工业大学": "西安",
    "西北大学": "西安",
    "兰州大学": "兰州",
    "南开大学": "天津",
    "天津大学": "天津",
    "河北大学": "保定",
    "山西大学": "太原",
    "内蒙古大学": "呼和浩特",
    "辽宁大学": "沈阳",
    "东北大学": "沈阳",
    "大连理工大学": "大连",
    "吉林大学": "长春",
    "东北师范大学": "长春",
    "哈尔滨工业大学": "哈尔滨",
    "哈尔滨工程大学": "哈尔滨",
    "黑龙江大学": "哈尔滨",
}
SCHOOL_CITY_HINTS.update({
    "北京交通大学": "北京",
    "北京科技大学": "北京",
    "北京邮电大学": "北京",
    "北京化工大学": "北京",
    "北京林业大学": "北京",
    "北京工业大学": "北京",
    "北京工商大学": "北京",
    "首都经济贸易大学": "北京",
    "首都师范大学": "北京",
    "首都医科大学": "北京",
    "中国传媒大学": "北京",
    "中国政法大学": "北京",
    "中国农业大学": "北京",
    "华北电力大学": "北京",
    "北京协和医学院": "北京",
    "中国科学院大学": "北京",
    "上海大学": "上海",
    "华东理工大学": "上海",
    "东华大学": "上海",
    "上海外国语大学": "上海",
    "上海理工大学": "上海",
    "上海师范大学": "上海",
    "上海海事大学": "上海",
    "上海海洋大学": "上海",
    "上海对外经贸大学": "上海",
    "上海立信会计金融学院": "上海",
    "天津财经大学": "天津",
    "天津工业大学": "天津",
    "天津师范大学": "天津",
    "天津科技大学": "天津",
    "天津理工大学": "天津",
    "河北工业大学": "天津",
    "重庆邮电大学": "重庆",
    "重庆交通大学": "重庆",
    "重庆师范大学": "重庆",
    "重庆理工大学": "重庆",
    "重庆工商大学": "重庆",
    "四川外国语大学": "重庆",
    "河北师范大学": "石家庄",
    "河北经贸大学": "石家庄",
    "河北科技大学": "石家庄",
    "河北地质大学": "石家庄",
    "河北医科大学": "石家庄",
    "燕山大学": "秦皇岛",
    "华北理工大学": "唐山",
    "河北农业大学": "保定",
    "山西财经大学": "太原",
    "中北大学": "太原",
    "山西师范大学": "太原",
    "山西医科大学": "太原",
    "山西农业大学": "晋中",
    "太原理工大学": "太原",
    "内蒙古工业大学": "呼和浩特",
    "内蒙古农业大学": "呼和浩特",
    "内蒙古师范大学": "呼和浩特",
    "内蒙古财经大学": "呼和浩特",
    "沈阳工业大学": "沈阳",
    "沈阳航空航天大学": "沈阳",
    "沈阳理工大学": "沈阳",
    "沈阳农业大学": "沈阳",
    "中国医科大学": "沈阳",
    "沈阳药科大学": "沈阳",
    "沈阳师范大学": "沈阳",
    "东北财经大学": "大连",
    "大连海事大学": "大连",
    "大连交通大学": "大连",
    "大连工业大学": "大连",
    "辽宁师范大学": "大连",
    "辽宁工程技术大学": "阜新",
    "吉林财经大学": "长春",
    "长春理工大学": "长春",
    "长春工业大学": "长春",
    "吉林农业大学": "长春",
    "长春师范大学": "长春",
    "北华大学": "吉林",
    "延边大学": "延吉",
    "东北林业大学": "哈尔滨",
    "东北农业大学": "哈尔滨",
    "哈尔滨理工大学": "哈尔滨",
    "哈尔滨商业大学": "哈尔滨",
    "哈尔滨师范大学": "哈尔滨",
    "东北石油大学": "大庆",
    "黑龙江八一农垦大学": "大庆",
    "南京农业大学": "南京",
    "南京航空航天大学": "南京",
    "南京理工大学": "南京",
    "南京邮电大学": "南京",
    "南京工业大学": "南京",
    "南京财经大学": "南京",
    "南京审计大学": "南京",
    "南京信息工程大学": "南京",
    "南京林业大学": "南京",
    "南京医科大学": "南京",
    "南京中医药大学": "南京",
    "中国药科大学": "南京",
    "江南大学": "无锡",
    "江苏大学": "镇江",
    "江苏科技大学": "镇江",
    "中国矿业大学": "徐州",
    "江苏师范大学": "徐州",
    "常州大学": "常州",
    "南通大学": "南通",
    "扬州大学": "扬州",
    "安徽大学": "合肥",
    "合肥工业大学": "合肥",
    "安徽农业大学": "合肥",
    "安徽医科大学": "合肥",
    "安徽建筑大学": "合肥",
    "安徽工业大学": "马鞍山",
    "安徽师范大学": "芜湖",
    "安徽工程大学": "芜湖",
    "安徽财经大学": "蚌埠",
    "淮北师范大学": "淮北",
    "安庆师范大学": "安庆",
    "中国科学技术大学": "合肥",
    "福建师范大学": "福州",
    "福建农林大学": "福州",
    "福建医科大学": "福州",
    "福建中医药大学": "福州",
    "闽江学院": "福州",
    "集美大学": "厦门",
    "华侨大学": "泉州",
    "泉州师范学院": "泉州",
    "江西财经大学": "南昌",
    "南昌大学": "南昌",
    "江西师范大学": "南昌",
    "江西农业大学": "南昌",
    "华东交通大学": "南昌",
    "江西科技师范大学": "南昌",
    "南昌航空大学": "南昌",
    "江西理工大学": "赣州",
    "东华理工大学": "南昌",
    "赣南师范大学": "赣州",
    "景德镇陶瓷大学": "景德镇",
    "山东师范大学": "济南",
    "山东财经大学": "济南",
    "山东建筑大学": "济南",
    "山东中医药大学": "济南",
    "齐鲁工业大学": "济南",
    "山东科技大学": "青岛",
    "青岛科技大学": "青岛",
    "青岛理工大学": "青岛",
    "青岛农业大学": "青岛",
    "青岛大学": "青岛",
    "山东理工大学": "淄博",
    "烟台大学": "烟台",
    "鲁东大学": "烟台",
    "山东工商学院": "烟台",
    "曲阜师范大学": "曲阜",
    "济宁医学院": "济宁",
    "聊城大学": "聊城",
    "河南财经政法大学": "郑州",
    "中原工学院": "郑州",
    "郑州航空工业管理学院": "郑州",
    "洛阳师范学院": "洛阳",
    "洛阳理工学院": "洛阳",
    "南阳理工学院": "南阳",
    "南阳师范学院": "南阳",
    "安阳师范学院": "安阳",
    "湖北大学": "武汉",
    "湖北工业大学": "武汉",
    "武汉科技大学": "武汉",
    "武汉工程大学": "武汉",
    "武汉纺织大学": "武汉",
    "湖北经济学院": "武汉",
    "湖北中医药大学": "武汉",
    "华中师范大学": "武汉",
    "华中农业大学": "武汉",
    "中国地质大学武汉": "武汉",
    "长江大学": "荆州",
    "三峡大学": "宜昌",
    "湖北师范大学": "黄石",
    "湖北汽车工业学院": "十堰",
    "湖南师范大学": "长沙",
    "长沙理工大学": "长沙",
    "湖南农业大学": "长沙",
    "湖南工商大学": "长沙",
    "湖南中医药大学": "长沙",
    "南华大学": "衡阳",
    "湖南科技大学": "湘潭",
    "湖南工业大学": "株洲",
    "吉首大学": "吉首",
    "广东工业大学": "广州",
    "广东外语外贸大学": "广州",
    "广东财经大学": "广州",
    "广东金融学院": "广州",
    "广州大学": "广州",
    "广州医科大学": "广州",
    "广州中医药大学": "广州",
    "华南师范大学": "广州",
    "南方医科大学": "广州",
    "广东技术师范大学": "广州",
    "广东海洋大学": "湛江",
    "五邑大学": "江门",
    "汕头大学": "汕头",
    "佛山大学": "佛山",
    "东莞理工学院": "东莞",
    "广西师范大学": "桂林",
    "桂林电子科技大学": "桂林",
    "桂林理工大学": "桂林",
    "广西民族大学": "南宁",
    "广西财经学院": "南宁",
    "广西医科大学": "南宁",
    "海南师范大学": "海口",
    "海南医科大学": "海口",
    "西南交通大学": "成都",
    "成都理工大学": "成都",
    "四川师范大学": "成都",
    "西华大学": "成都",
    "西南民族大学": "成都",
    "西南石油大学": "成都",
    "成都中医药大学": "成都",
    "成都信息工程大学": "成都",
    "四川农业大学": "雅安",
    "西南科技大学": "绵阳",
    "西华师范大学": "南充",
    "贵州师范大学": "贵阳",
    "贵州财经大学": "贵阳",
    "贵州医科大学": "贵阳",
    "昆明理工大学": "昆明",
    "云南师范大学": "昆明",
    "云南财经大学": "昆明",
    "云南民族大学": "昆明",
    "西南林业大学": "昆明",
    "陕西师范大学": "西安",
    "西安电子科技大学": "西安",
    "长安大学": "西安",
    "西安理工大学": "西安",
    "西安建筑科技大学": "西安",
    "西安科技大学": "西安",
    "西安工业大学": "西安",
    "西安邮电大学": "西安",
    "西安财经大学": "西安",
    "西北农林科技大学": "咸阳",
    "西北师范大学": "兰州",
    "兰州交通大学": "兰州",
    "兰州理工大学": "兰州",
    "兰州财经大学": "兰州",
    "甘肃政法大学": "兰州",
    "青海大学": "西宁",
    "青海师范大学": "西宁",
    "宁夏大学": "银川",
    "北方民族大学": "银川",
    "新疆大学": "乌鲁木齐",
    "新疆财经大学": "乌鲁木齐",
    "新疆师范大学": "乌鲁木齐",
    "石河子大学": "石河子",
})


CITY_SCHOOL_SUPPLEMENTS = {
    "黄山": ["黄山学院"],
    "柳州": ["广西科技大学", "柳州工学院"],
    "南宁": [
        "广西大学",
        "广西医科大学",
        "广西中医药大学",
        "南宁师范大学",
        "广西民族大学",
        "广西艺术学院",
        "广西职业师范学院",
        "南宁学院",
        "广西警察学院",
        "广西农业职业技术大学",
        "广西民族大学相思湖学院",
        "南宁师范大学师园学院",
        "广西中医药大学赛恩斯新医药学院",
        "广西外国语学院",
    ],
    "桂林": [
        "广西师范大学",
        "桂林电子科技大学",
        "桂林理工大学",
        "桂林医学院",
        "桂林航天工业学院",
        "桂林旅游学院",
        "桂林学院",
        "桂林信息科技学院",
        "南宁理工学院",
    ],
    "百色": ["右江民族医学院", "百色学院"],
    "河池": ["河池学院"],
    "玉林": ["玉林师范学院"],
    "崇左": ["广西民族师范学院"],
    "梧州": ["梧州学院"],
    "来宾": ["广西科技师范学院"],
    "钦州": ["北部湾大学"],
    "贺州": ["贺州学院"],
    "北海": ["北京航空航天大学北海学院"],
}


HEADER_ALIASES = {
    "id": ["学号", "学生编号", "考生编号", "录取编号", "id", "studentid"],
    "name": ["姓名", "名字", "学生姓名", "name"],
    "gender": ["性别", "男女", "gender"],
    "phone": ["钉钉手机号", "手机", "手机号", "联系电话", "电话"],
    "origin": ["户口地", "户籍地", "生源地", "生源省份", "籍贯", "家乡", "省份"],
    "home_school": ["是否本校", "本校", "本校升学", "校内升学"],
    "local": ["是否本地", "本地", "本市"],
    "undergrad_school": ["本科毕业单位", "本科毕业院校", "本科院校", "本科毕业学校", "毕业院校"],
    "undergrad_city": [
        "本科学校所在地",
        "本科所在地",
        "本科院校所在地",
        "本科院校所在城市",
        "本科院校所在省市",
        "本科毕业院校所在地",
        "本科毕业学校所在地",
        "本科学校所在省市",
        "毕业院校所在地",
        "毕业学校所在地",
        "毕业学校所在城市",
        "学校所在地",
        "本科城市",
    ],
    "intent": ["协同强意向", "意向室友", "希望同住", "指定室友", "想跟谁住", "室友意向", "是否有明确希望同住的室友"],
    "smoking": ["抽烟", "抽烟习惯", "您的抽烟情况及对室友的要求是", "吸烟", "是否抽烟"],
    "sleep": ["作息", "就寝作息", "睡觉时间", "熄灯时间", "准备就寝时间"],
    "game_freq": ["打游戏", "游戏频率", "电子游戏", "连麦开麦频率"],
    "game_tolerance": ["游戏耐受度", "对室友打游戏的接受度", "开麦接受度"],
    "noise": ["噪音", "噪声", "声音敏感度", "噪音敏感度"],
    "hygiene": ["卫生", "卫生习惯", "整洁", "寝室卫生"],
    "ac_temp": ["空调温度", "空调", "温度偏好"],
    "nap": ["午睡习惯", "午睡", "是否午睡"],
    "social": ["社交偏好", "社交", "寝室氛围"],
    "hobbies": ["业余爱好", "爱好", "兴趣爱好"],
    "diet": ["饮食习惯", "饮食", "口味"],
    "remark": ["备注", "备注信息", "备注列", "特殊情况", "特殊要求", "住宿需求", "宿舍需求", "补充说明", "其他说明"],
}


def now_ms() -> int:
    return int(time.time() * 1000)


def normalize_header(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = re.sub(r"[\s:：()（）【】\[\]、，,。._\-*/]+", "", text)
    return text


ALIAS_INDEX = {
    field: {normalize_header(alias) for alias in aliases}
    for field, aliases in HEADER_ALIASES.items()
}


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def norm_gender(value: Any) -> str:
    text = clean_text(value)
    if "女" in text or text.lower() in {"f", "female"}:
        return "女"
    if "男" in text or text.lower() in {"m", "male"}:
        return "男"
    return text or "未填"


def normalize_bool(value: Any) -> bool:
    text = clean_text(value).lower()
    if not text:
        return False
    normalized = normalize_header(text)
    negative_values = {
        "否",
        "不是",
        "非",
        "无",
        "没有",
        "没",
        "no",
        "false",
        "0",
        "n",
    }
    negative_phrases = ["不是", "非本校", "非本地", "非本市", "外地", "否", "没有", "无", "no", "false"]
    if normalized in negative_values or any(phrase in text for phrase in negative_phrases):
        return False
    return any(key in text for key in ["是", "本校", "本地", "yes", "true", "1"])


def compact_location(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return ""
    for municipality in ("北京", "上海", "天津", "重庆"):
        if municipality in text:
            return municipality
    for city in sorted(CITY_NAME_HINTS, key=len, reverse=True):
        if city in text:
            return city
    text = re.sub(r"(省|市|自治区|壮族自治区|回族自治区|维吾尔自治区|特别行政区)$", "", text)
    return text


_SCHOOL_CITY_MAP_CACHE: dict[str, str] | None = None
_SCHOOL_CITY_MAP_MTIME: float | None = None


def csv_row_value(row: dict[str, Any], aliases: tuple[str, ...]) -> str:
    alias_set = {normalize_header(alias) for alias in aliases}
    for key, value in row.items():
        if normalize_header(key) in alias_set:
            return clean_text(value)
    return ""


def load_school_city_map() -> dict[str, str]:
    global _SCHOOL_CITY_MAP_CACHE, _SCHOOL_CITY_MAP_MTIME
    try:
        mtime = SCHOOL_CITY_MAP_FILE.stat().st_mtime
    except FileNotFoundError:
        _SCHOOL_CITY_MAP_CACHE = {}
        _SCHOOL_CITY_MAP_MTIME = None
        return {}

    if _SCHOOL_CITY_MAP_CACHE is not None and _SCHOOL_CITY_MAP_MTIME == mtime:
        return _SCHOOL_CITY_MAP_CACHE

    mapping: dict[str, str] = {}
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with SCHOOL_CITY_MAP_FILE.open("r", encoding=encoding, newline="") as file:
                reader = csv.DictReader(file)
                for row in reader:
                    school = csv_row_value(row, ("学校名称", "院校名称", "本科院校", "本科学校", "学校"))
                    city = csv_row_value(row, ("所在地", "所在城市", "城市", "本科所在地", "本科院校所在地"))
                    school = clean_text(school)
                    city = compact_location(city)
                    if school and city:
                        mapping[school] = city
            break
        except UnicodeDecodeError:
            continue

    _SCHOOL_CITY_MAP_CACHE = mapping
    _SCHOOL_CITY_MAP_MTIME = mtime
    return mapping


def school_city_hints() -> dict[str, str]:
    hints = dict(SCHOOL_CITY_HINTS)
    hints.update(load_school_city_map())
    return hints


def load_school_city_records() -> dict[str, tuple[str, str]]:
    records = {school: (city, "项目内置映射") for school, city in SCHOOL_CITY_HINTS.items()}
    if not SCHOOL_CITY_MAP_FILE.exists():
        return records
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with SCHOOL_CITY_MAP_FILE.open("r", encoding=encoding, newline="") as file:
                reader = csv.DictReader(file)
                for row in reader:
                    school = csv_row_value(row, ("学校名称", "院校名称", "本科院校", "本科学校", "学校"))
                    city = csv_row_value(row, ("所在地", "所在城市", "城市", "本科所在地", "本科院校所在地"))
                    source = csv_row_value(row, ("来源", "数据来源")) or "映射表"
                    school = clean_text(school)
                    city = compact_location(city)
                    if school and city:
                        records[school] = (city, source)
            break
        except UnicodeDecodeError:
            continue
    return records


def save_school_city_records(records: dict[str, tuple[str, str]]) -> None:
    SCHOOL_CITY_MAP_FILE.parent.mkdir(parents=True, exist_ok=True)
    with SCHOOL_CITY_MAP_FILE.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(["学校名称", "所在地", "来源"])
        for school in sorted(records):
            city, source = records[school]
            writer.writerow([school, city, source])


def city_school_supplement_updates(cities: set[str]) -> dict[str, tuple[str, str]]:
    updates: dict[str, tuple[str, str]] = {}
    for city in cities:
        for school in CITY_SCHOOL_SUPPLEMENTS.get(city, []):
            updates[school] = (city, "同城院校补充")
    return updates


def update_school_city_map_from_rows(rows: list[dict[str, str]]) -> tuple[int, int, list[str]]:
    records = load_school_city_records()
    updates: dict[str, tuple[str, str]] = {}
    involved_cities: set[str] = set()

    for row in rows:
        school = find_value(row, "undergrad_school")
        direct_city = compact_location(find_value(row, "undergrad_city"))
        inferred_city = infer_undergrad_city(school)
        city = direct_city or inferred_city
        if city:
            involved_cities.add(city)
        if school and direct_city:
            updates[school] = (direct_city, "学生基本信息表")

    for school, value in city_school_supplement_updates(involved_cities).items():
        updates.setdefault(school, value)

    added = 0
    updated = 0
    changed_schools: list[str] = []
    for school, (city, source) in updates.items():
        old = records.get(school)
        if old is None:
            added += 1
            changed_schools.append(school)
            records[school] = (city, source)
        elif old[0] != city:
            updated += 1
            changed_schools.append(school)
            records[school] = (city, source)

    if added or updated:
        save_school_city_records(records)
        global _SCHOOL_CITY_MAP_CACHE, _SCHOOL_CITY_MAP_MTIME
        _SCHOOL_CITY_MAP_CACHE = None
        _SCHOOL_CITY_MAP_MTIME = None

    return added, updated, changed_schools


def is_home_school_name(value: str) -> bool:
    normalized = normalize_header(value)
    return any(normalize_header(name) in normalized for name in HOME_SCHOOL_NAMES)


def infer_undergrad_city(school: str) -> str:
    normalized = normalize_header(school)
    hints = school_city_hints()
    for keyword, city in hints.items():
        if normalize_header(keyword) == normalized:
            return city
    for keyword, city in sorted(hints.items(), key=lambda item: len(normalize_header(item[0])), reverse=True):
        keyword_normalized = normalize_header(keyword)
        if keyword_normalized and keyword_normalized in normalized:
            return city
    for city in CITY_NAME_HINTS:
        if city in school:
            return city
    return ""


def find_value(row: dict[str, Any], field: str) -> str:
    aliases = ALIAS_INDEX[field]
    for key, value in row.items():
        if normalize_header(key) in aliases:
            return clean_text(value)
    for key, value in row.items():
        normalized_key = normalize_header(key)
        if any(alias and len(alias) >= 2 and (alias in normalized_key or normalized_key in alias) for alias in aliases):
            return clean_text(value)
    return ""


def table_to_rows(headers: list[Any], data_rows: list[tuple[Any, ...]]) -> list[dict[str, str]]:
    keys = [clean_text(h) or f"列{i + 1}" for i, h in enumerate(headers)]
    rows: list[dict[str, str]] = []
    for values in data_rows:
        if not any(clean_text(v) for v in values):
            continue
        row = {keys[i]: clean_text(values[i]) if i < len(values) else "" for i in range(len(keys))}
        rows.append(row)
    return rows


def read_table(file_bytes: bytes, filename: str) -> list[dict[str, str]]:
    suffix = Path(filename or "").suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        workbook = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        sheet = workbook.active
        all_rows = list(sheet.iter_rows(values_only=True))
        if not all_rows:
            return []
        header_index = 0
        for index, row in enumerate(all_rows[:10]):
            normalized = {normalize_header(cell) for cell in row if clean_text(cell)}
            if normalized & (ALIAS_INDEX["id"] | ALIAS_INDEX["name"]):
                header_index = index
                break
        return table_to_rows(list(all_rows[header_index]), all_rows[header_index + 1 :])

    for encoding in ["utf-8-sig", "utf-8", "gb18030"]:
        try:
            text = file_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            text = ""
    if not text:
        raise ValueError("无法识别文件编码，请使用 .xlsx、UTF-8 CSV 或 GB18030 CSV。")

    sample = text[:2048]
    delimiter = "\t" if "\t" in sample else ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
        delimiter = dialect.delimiter
    except csv.Error:
        pass
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = list(reader)
    if not rows:
        return []
    return table_to_rows(rows[0], rows[1:])


def normalize_smoking(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "neutral", "不抽烟/不介意"
    normalized = normalize_header(text)
    if normalized in {"是", "yes", "y", "true", "1"}:
        return "smoker", "有抽烟习惯"
    if normalized in {"否", "无", "不", "no", "n", "false", "0"}:
        return "neutral", "不抽烟"
    if any(key in text for key in ["本人有抽烟", "有抽烟", "抽烟习惯", "吸烟", "烟民"]):
        return "smoker", "有抽烟习惯"
    if "不介意" in text:
        return "neutral", "不抽烟/不介意"
    if any(key in text for key in ["极度介意", "介意", "无烟", "禁止", "不能接受", "不要抽烟", "不接受抽烟"]):
        return "sensitive", "不抽烟且介意"
    return "neutral", text


def normalize_sleep(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "normal", "23:00 左右"
    if any(key in text for key in ["22", "早睡", "考研", "十点"]):
        return "early", "22:00 前"
    if any(key in text for key in ["24", "0点", "零点", "熬夜", "修仙"]):
        return "late", "24:00 后"
    return "normal", text


def normalize_game_freq(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "medium", "偶尔游戏"
    if any(key in text for key in ["从不", "不玩", "几乎不"]):
        return "low", "从不玩"
    if any(key in text for key in ["经常", "开黑", "开麦", "熬夜", "高频"]):
        return "high", "经常游戏/开麦"
    return "medium", text


def normalize_game_tolerance(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "moderate", "不熬夜可接受"
    if "完全不介意" in text or "同好" in text or "抗干扰" in text:
        return "tolerant", "完全不介意"
    if any(key in text for key in ["比较介意", "介意", "希望室友", "不打", "极少"]):
        return "sensitive", "比较介意"
    return "moderate", text


def normalize_noise(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "moderate", "一般"
    if any(key in text for key in ["敏感", "安静", "介意", "怕吵"]):
        return "sensitive", "喜静"
    if any(key in text for key in ["不介意", "热闹", "无所谓"]):
        return "tolerant", "不介意"
    return "moderate", text


def normalize_hygiene(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "normal", "常规"
    if any(key in text for key in ["非常", "干净", "整洁", "高"]):
        return "high", "整洁要求高"
    if any(key in text for key in ["随意", "一般", "普通"]):
        return "normal", text
    return "normal", text


def normalize_ac(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "mid", "25-26 度"
    match = re.search(r"(\d{2})", text)
    if match:
        temp = int(match.group(1))
        if temp <= 24:
            return "cool", f"{temp} 度偏凉"
        if temp >= 27:
            return "warm", f"{temp} 度偏暖"
        return "mid", f"{temp} 度"
    if any(key in text for key in ["凉", "低"]):
        return "cool", text
    if any(key in text for key in ["暖", "高"]):
        return "warm", text
    return "mid", text


def normalize_nap(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "flexible", "灵活"
    if any(key in text for key in ["不午睡", "没有", "否"]):
        return "no", "不午睡"
    if any(key in text for key in ["午睡", "需要", "习惯", "是"]):
        return "yes", "需要午睡"
    return "flexible", text


def normalize_social(value: str) -> tuple[str, str]:
    text = clean_text(value)
    if not text:
        return "neutral", "均可"
    if any(key in text for key in ["热闹", "温馨", "一起", "聊天"]):
        return "warm", "热闹温馨"
    if any(key in text for key in ["边界", "安静", "独立", "互不打扰"]):
        return "boundary", "边界感"
    return "neutral", text


def analyze_remark(value: str) -> dict[str, Any]:
    text = clean_text(value)
    if not text:
        return {"severity": 0, "tags": [], "summary": ""}
    keywords = {
        "健康": ["过敏", "疾病", "哮喘", "失眠", "抑郁", "焦虑", "药", "病"],
        "饮食": ["清真", "素食", "忌口", "过敏源"],
        "安静": ["安静", "怕吵", "浅睡", "耳塞"],
        "强意向": ["必须", "希望", "指定", "一起", "同住", "同寝", "同宿舍", "室友", "舍友"],
    }
    tags = [tag for tag, words in keywords.items() if any(word in text for word in words)]
    severity = min(10, 3 + len(tags) * 2 + (2 if any(key in text for key in ["必须", "严重", "不能"]) else 0))
    return {"severity": severity, "tags": tags, "summary": text[:80]}


def remark_when(value: str, keywords: list[str]) -> str:
    text = clean_text(value)
    if not text:
        return ""
    if any(keyword in text for keyword in keywords):
        return text
    return ""


def extract_room_preference(value: str) -> str:
    text = clean_text(value)
    if not text:
        return ""
    preferences: list[str] = []
    preference_keywords = [
        "朝南",
        "南向",
        "阳面",
        "采光",
        "朝北",
        "北向",
        "阴面",
        "朝向",
        "低楼层",
        "高楼层",
        "下铺",
        "上铺",
        "靠窗",
        "远离厕所",
        "近卫生间",
    ]
    for keyword in preference_keywords:
        if keyword in text and keyword not in preferences:
            preferences.append(keyword)
    return "、".join(preferences)


def parse_student(official: dict[str, str], survey: dict[str, str] | None, row_index: int) -> dict[str, Any]:
    survey = survey or {}
    missing_survey = not bool(survey)
    student_id = find_value(official, "id") or find_value(survey, "id") or f"NOID-{row_index}"
    name = find_value(official, "name") or find_value(survey, "name") or f"未命名{row_index}"
    gender = norm_gender(find_value(official, "gender") or find_value(survey, "gender"))
    origin = compact_location(find_value(official, "origin"))
    undergrad_school = find_value(official, "undergrad_school")
    undergrad_city = compact_location(find_value(official, "undergrad_city")) or infer_undergrad_city(undergrad_school)
    home_school = normalize_bool(find_value(official, "home_school")) or is_home_school_name(undergrad_school)
    local = (
        normalize_bool(find_value(official, "local"))
        or any(keyword in origin for keyword in LOCAL_ORIGIN_KEYWORDS)
    )
    remark = find_value(survey, "remark")

    smoking_raw = find_value(survey, "smoking") or remark_when(remark, ["抽烟", "吸烟", "烟", "无烟"])
    sleep_raw = find_value(survey, "sleep") or remark_when(remark, ["作息", "早睡", "晚睡", "熬夜", "睡", "22", "23", "24", "0点"])
    game_raw = find_value(survey, "game_freq") or remark_when(remark, ["游戏", "电竞", "开黑", "开麦", "连麦"])
    game_tol_raw = find_value(survey, "game_tolerance") or remark_when(remark, ["游戏", "电竞", "开黑", "开麦", "连麦", "介意", "不打"])
    noise_raw = find_value(survey, "noise") or remark_when(remark, ["安静", "噪音", "噪声", "吵", "浅睡", "怕吵", "声音"])
    hygiene_raw = find_value(survey, "hygiene") or remark_when(remark, ["卫生", "干净", "整洁"])
    ac_raw = find_value(survey, "ac_temp") or remark_when(remark, ["空调", "温度"])
    if not ac_raw and re.search(r"\d{2}\s*度", remark):
        ac_raw = remark
    nap_raw = find_value(survey, "nap") or remark_when(remark, ["午睡"])
    social_raw = find_value(survey, "social") or remark_when(remark, ["热闹", "温馨", "边界", "独立", "互不打扰"])

    smoking, smoking_label = normalize_smoking(smoking_raw)
    sleep, sleep_label = normalize_sleep(sleep_raw)
    game_freq, game_label = normalize_game_freq(game_raw)
    game_tol, game_tol_label = normalize_game_tolerance(game_tol_raw)
    noise, noise_label = normalize_noise(noise_raw)
    hygiene, hygiene_label = normalize_hygiene(hygiene_raw)
    ac_temp, ac_label = normalize_ac(ac_raw)
    nap, nap_label = normalize_nap(nap_raw)
    social, social_label = normalize_social(social_raw)
    remark_ai = analyze_remark(remark)
    diet = find_value(survey, "diet") or remark_when(remark, ["清真", "素食", "忌口", "过敏", "辣", "清淡", "饮食"])

    return {
        "id": student_id,
        "name": name,
        "gender": gender,
        "phone": find_value(survey, "phone") or find_value(official, "phone"),
        "origin": origin,
        "isHomeSchool": home_school,
        "isLocal": local,
        "undergradSchool": undergrad_school,
        "undergradCity": undergrad_city,
        "intent": find_value(survey, "intent"),
        "smoking": smoking,
        "smokingLabel": smoking_label,
        "sleep": sleep,
        "sleepLabel": sleep_label,
        "gameFreq": game_freq,
        "gameLabel": game_label,
        "gameTolerance": game_tol,
        "gameToleranceLabel": game_tol_label,
        "noise": noise,
        "noiseLabel": noise_label,
        "hygiene": hygiene,
        "hygieneLabel": hygiene_label,
        "acTemp": ac_temp,
        "acLabel": ac_label,
        "nap": nap,
        "napLabel": nap_label,
        "social": social,
        "socialLabel": social_label,
        "hobbies": find_value(survey, "hobbies"),
        "diet": diet,
        "remark": remark,
        "remarkAI": remark_ai,
        "remarkRoommateIds": [],
        "remarkRoommates": [],
        "preferredRoommateIds": [],
        "preferredRoommates": [],
        "avoidRoommateIds": [],
        "avoidRoommates": [],
        "roomPreference": extract_room_preference(remark),
        "missingSurvey": missing_survey,
        "rawSurvey": survey,
        "rawOfficial": official,
    }


def merge_students(official_rows: list[dict[str, str]], survey_rows: list[dict[str, str]]) -> tuple[list[dict[str, Any]], list[str]]:
    warnings: list[str] = []
    survey_by_id: dict[str, dict[str, str]] = {}
    survey_by_name: dict[str, dict[str, str]] = {}
    for row_num, row in enumerate(survey_rows, start=2):
        student_id = find_value(row, "id")
        name = find_value(row, "name")
        if student_id:
            if student_id in survey_by_id:
                warnings.append(f"问卷表第 {row_num} 行学号 {student_id} 重复，系统采用后出现的记录。")
            survey_by_id[student_id] = row
        if name:
            survey_by_name[name] = row

    students: list[dict[str, Any]] = []
    official_ids: set[str] = set()
    missing_undergrad_schools: set[str] = set()
    for row_num, row in enumerate(official_rows, start=2):
        student_id = find_value(row, "id")
        name = find_value(row, "name")
        if not student_id:
            warnings.append(f"官方名单第 {row_num} 行缺失学号，系统临时生成编号用于看板展示。")
        else:
            official_ids.add(student_id)
        survey = survey_by_id.get(student_id)
        if not survey and name and name in survey_by_name:
            survey = survey_by_name[name]
            warnings.append(f"官方名单第 {row_num} 行 {name} 未按学号匹配到问卷，已按姓名兜底对齐。")
        if not survey:
            warnings.append(f"名单中 {name or student_id} 未填写问卷，已使用中间态默认画像参与匹配。")
        student = parse_student(row, survey, row_num)
        if not student["undergradCity"]:
            missing_undergrad_schools.add(student["undergradSchool"] or f"{student['name']}（未填本科院校）")
        students.append(student)

    extra_survey = sorted(set(survey_by_id) - official_ids)
    for student_id in extra_survey[:20]:
        name = find_value(survey_by_id[student_id], "name") or student_id
        warnings.append(f"问卷中 {name} 不在官方名单内，未纳入最终分配。")
    if len(extra_survey) > 20:
        warnings.append(f"另有 {len(extra_survey) - 20} 条问卷记录不在官方名单内。")
    if missing_undergrad_schools:
        schools = "、".join(sorted(missing_undergrad_schools)[:30])
        suffix = f"；另有 {len(missing_undergrad_schools) - 30} 所未列出" if len(missing_undergrad_schools) > 30 else ""
        warnings.append(f"以下本科院校未识别所在地，已跳过本科同城匹配：{schools}{suffix}。")

    annotate_remark_roommates(students)
    return students, warnings


def hard_conflict(a: dict[str, Any], b: dict[str, Any]) -> list[str]:
    conflicts: list[str] = []
    if a["gender"] != b["gender"]:
        conflicts.append("性别不一致")
    if (a["smoking"] == "sensitive" and b["smoking"] == "smoker") or (
        b["smoking"] == "sensitive" and a["smoking"] == "smoker"
    ):
        conflicts.append("抽烟底线冲突")
    if {a["sleep"], b["sleep"]} == {"early", "late"}:
        conflicts.append("极端作息冲突")
    return conflicts


def roommate_avoidance(a: dict[str, Any], b: dict[str, Any]) -> list[str]:
    if b.get("id") in set(a.get("avoidRoommateIds", [])) or a.get("id") in set(b.get("avoidRoommateIds", [])):
        return ["备注回避同住"]
    return []


def placement_conflict(a: dict[str, Any], b: dict[str, Any]) -> list[str]:
    return hard_conflict(a, b) + roommate_avoidance(a, b)


def pair_score(a: dict[str, Any], b: dict[str, Any]) -> int:
    conflicts = hard_conflict(a, b)
    if conflicts:
        return 10000 * len(conflicts)
    score = 0
    sleep_order = {"early": 0, "normal": 1, "late": 2}
    game_order = {"low": 0, "medium": 1, "high": 2}
    noise_order = {"sensitive": 0, "moderate": 1, "tolerant": 2}
    ac_order = {"cool": 0, "mid": 1, "warm": 2}

    score += abs(sleep_order.get(a["sleep"], 1) - sleep_order.get(b["sleep"], 1)) * 100
    score += abs(game_order.get(a["gameFreq"], 1) - game_order.get(b["gameFreq"], 1)) * 18
    if (a["gameFreq"] == "high" and b["gameTolerance"] == "sensitive") or (
        b["gameFreq"] == "high" and a["gameTolerance"] == "sensitive"
    ):
        score += 45
    score += abs(noise_order.get(a["noise"], 1) - noise_order.get(b["noise"], 1)) * 16
    if a["hygiene"] != b["hygiene"]:
        score += 10
    score += abs(ac_order.get(a["acTemp"], 1) - ac_order.get(b["acTemp"], 1)) * 8
    if a["nap"] != b["nap"] and "flexible" not in {a["nap"], b["nap"]}:
        score += 8
    if a["social"] != b["social"] and "neutral" not in {a["social"], b["social"]}:
        score += 8
    if roommate_avoidance(a, b):
        score += 8000
    if preferred_pair(a, b):
        score -= 5000

    if a.get("undergradSchool") and a.get("undergradSchool") == b.get("undergradSchool"):
        score -= 14
    elif a.get("undergradCity") and a.get("undergradCity") == b.get("undergradCity"):
        score -= 10
    elif a.get("origin") and a.get("origin") == b.get("origin"):
        score -= 5
    return score


def preferred_pair(a: dict[str, Any], b: dict[str, Any]) -> bool:
    return b.get("id") in set(a.get("preferredRoommateIds", [])) or a.get("id") in set(b.get("preferredRoommateIds", []))


def unmatched_preference_penalty(member: dict[str, Any], members: list[dict[str, Any]]) -> int:
    preferred_ids = set(member.get("preferredRoommateIds", []))
    if not preferred_ids:
        return 0
    room_ids = {student["id"] for student in members if student["id"] != member["id"]}
    return 0 if preferred_ids & room_ids else 2500


def room_score(members: list[dict[str, Any]]) -> int:
    score = 0
    for i, first in enumerate(members):
        for second in members[i + 1 :]:
            score += pair_score(first, second)
    for member in members:
        score += unmatched_preference_penalty(member, members)
    if members and not any(s["isHomeSchool"] or s["isLocal"] for s in members):
        score += 20
    origins = [s["origin"] for s in members if s["origin"]]
    if len(origins) >= 3:
        most_common = Counter(origins).most_common(1)[0][1]
        if most_common >= 3:
            score += (most_common - 2) * 6
    return score


def room_meta(members: list[dict[str, Any]]) -> dict[str, Any]:
    conflicts: list[str] = []
    ties: list[str] = []
    for i, first in enumerate(members):
        for second in members[i + 1 :]:
            for conflict in placement_conflict(first, second):
                conflicts.append(f"{first['name']} / {second['name']}：{conflict}")
            if first.get("undergradSchool") and first.get("undergradSchool") == second.get("undergradSchool"):
                ties.append(f"{first['name']} / {second['name']}：本科同校 {first['undergradSchool']}")
            elif first.get("undergradCity") and first.get("undergradCity") == second.get("undergradCity"):
                ties.append(f"{first['name']} / {second['name']}：本科同城 {first['undergradCity']}")
            elif first.get("origin") and first.get("origin") == second.get("origin"):
                ties.append(f"{first['name']} / {second['name']}：生源同乡 {first['origin']}")
            if preferred_pair(first, second):
                ties.append(f"{first['name']} / {second['name']}：备注意向同住")
    anchors = [s["name"] for s in members if s["isHomeSchool"] or s["isLocal"]]
    return {
        "score": room_score(members),
        "conflicts": conflicts,
        "ties": ties,
        "anchors": anchors,
    }


class UnionFind:
    def __init__(self, keys: list[str]):
        self.parent = {key: key for key in keys}

    def find(self, key: str) -> str:
        while self.parent[key] != key:
            self.parent[key] = self.parent[self.parent[key]]
            key = self.parent[key]
        return key

    def union(self, a: str, b: str) -> None:
        root_a = self.find(a)
        root_b = self.find(b)
        if root_a != root_b:
            self.parent[root_b] = root_a


def mentioned_roommate_targets(
    text: str,
    student: dict[str, Any],
    id_map: dict[str, dict[str, Any]],
    name_map: dict[str, dict[str, Any]],
    target_kind: str = "prefer",
) -> set[str]:
    text = clean_text(text)
    if not text:
        return set()
    avoid_phrases = [
        "不是很想",
        "不太想",
        "不大想",
        "没有很想",
        "不希望",
        "不愿意",
        "不想",
        "不要",
        "尽量不要",
        "避开",
        "不能和",
        "不和",
        "别和",
        "不同住",
        "不一起",
        "冲突",
        "矛盾",
        "关系不好",
        "气场太强",
        "不熟",
        "不太熟",
        "代填",
        "帮填",
        "填报人",
        "不要误会",
    ]
    intent_phrases = ["一起", "同住", "同寝", "同宿舍", "一个寝室", "一间", "室友", "舍友", "希望", "指定", "想和", "想跟", "安排"]
    targets: set[str] = set()
    clauses = [clause.strip() for clause in re.split(r"[，,。；;\n\r]+", text) if clause.strip()]
    for clause in clauses:
        has_avoid_phrase = any(phrase in clause for phrase in avoid_phrases)
        if target_kind == "prefer" and has_avoid_phrase:
            continue
        if target_kind == "avoid" and not has_avoid_phrase:
            continue
        has_intent_phrase = any(phrase in clause for phrase in intent_phrases)
        for token in re.findall(r"\d{4,20}", clause):
            if token in id_map and token != student["id"]:
                targets.add(token)
                has_intent_phrase = True
        mentioned_names = [name for name in name_map if name and name != student["name"] and name in clause]
        if target_kind == "avoid" and mentioned_names:
            has_intent_phrase = True
        if target_kind == "prefer" and not has_intent_phrase and mentioned_names:
            compact_clause = re.sub(r"[\s、/|+，,。；;（）()：:和跟]+", "", clause)
            compact_names = "".join(mentioned_names)
            has_intent_phrase = len(clause) <= 24 or compact_clause == compact_names
        if not has_intent_phrase:
            continue
        for name, target in name_map.items():
            if name and name != student["name"] and name in clause:
                targets.add(target["id"])
    return targets


def intent_targets(student: dict[str, Any], id_map: dict[str, dict[str, Any]], name_map: dict[str, dict[str, Any]]) -> set[str]:
    targets: set[str] = set()
    for field in ["intent", "remark"]:
        targets.update(mentioned_roommate_targets(clean_text(student.get(field)), student, id_map, name_map, "prefer"))
        targets.difference_update(mentioned_roommate_targets(clean_text(student.get(field)), student, id_map, name_map, "avoid"))
    return targets


def annotate_remark_roommates(students: list[dict[str, Any]]) -> None:
    id_map = {s["id"]: s for s in students}
    name_map = {s["name"]: s for s in students if s["name"]}
    for student in students:
        avoid_ids = mentioned_roommate_targets(clean_text(student.get("remark")), student, id_map, name_map, "avoid")
        target_ids = mentioned_roommate_targets(clean_text(student.get("remark")), student, id_map, name_map, "prefer") - avoid_ids
        preferred_ids = intent_targets(student, id_map, name_map) - avoid_ids
        ordered_targets = [other for other in students if other["id"] in target_ids]
        ordered_preferred = [other for other in students if other["id"] in preferred_ids]
        ordered_avoids = [other for other in students if other["id"] in avoid_ids]
        student["remarkRoommateIds"] = [target["id"] for target in ordered_targets]
        student["remarkRoommates"] = [target["name"] for target in ordered_targets]
        student["preferredRoommateIds"] = [target["id"] for target in ordered_preferred]
        student["preferredRoommates"] = [target["name"] for target in ordered_preferred]
        student["avoidRoommateIds"] = [target["id"] for target in ordered_avoids]
        student["avoidRoommates"] = [target["name"] for target in ordered_avoids]


def build_groups(students: list[dict[str, Any]], room_size: int) -> tuple[list[list[dict[str, Any]]], list[str]]:
    warnings: list[str] = []
    ids = [s["id"] for s in students]
    id_map = {s["id"]: s for s in students}
    name_map = {s["name"]: s for s in students if s["name"]}
    intents = {s["id"]: intent_targets(s, id_map, name_map) for s in students}
    union_find = UnionFind(ids)

    for student in students:
        for target_id in intents[student["id"]]:
            target = id_map[target_id]
            conflicts = placement_conflict(student, target)
            if conflicts:
                warnings.append(f"{student['name']} 与 {target['name']} 存在 {'、'.join(conflicts)}，未强制绑定。")
                continue
            union_find.union(student["id"], target_id)

    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for student in students:
        grouped[union_find.find(student["id"])].append(student)

    groups: list[list[dict[str, Any]]] = []
    for group in grouped.values():
        if len(group) > room_size:
            names = "、".join(s["name"] for s in group)
            warnings.append(f"强意向组 {names} 超过 {room_size} 人，系统已拆分为单人参与匹配。")
            groups.extend([[student] for student in group])
        else:
            groups.append(group)
    return groups, warnings


def group_constraint_rank(group: list[dict[str, Any]]) -> tuple[int, int, int, int, int]:
    preferences = sum(len(s.get("preferredRoommateIds", [])) for s in group)
    smokers = sum(1 for s in group if s["smoking"] == "smoker")
    sensitive = sum(1 for s in group if s["smoking"] == "sensitive")
    extremes = sum(1 for s in group if s["sleep"] in {"early", "late"})
    remarks = sum(int(s["remarkAI"]["severity"]) for s in group)
    return (len(group), preferences, smokers + sensitive, extremes, remarks)


def can_place(current: list[dict[str, Any]], group: list[dict[str, Any]]) -> bool:
    for existing in current:
        for incoming in group:
            if placement_conflict(existing, incoming):
                return False
    return True


def group_delta_score(current: list[dict[str, Any]], group: list[dict[str, Any]], allow_conflict: bool = False) -> int | None:
    if not current:
        return room_score(group)
    if not allow_conflict and not can_place(current, group):
        return None
    return room_score(current + group) - room_score(current)


def allocate_gender(students: list[dict[str, Any]], room_size: int, gender: str, start_number: int) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[str]]:
    warnings: list[str] = []
    groups, group_warnings = build_groups(students, room_size)
    warnings.extend(group_warnings)
    full_rooms = len(students) // room_size
    groups.sort(key=group_constraint_rank, reverse=True)
    rooms: list[dict[str, Any]] = []
    unassigned = groups[:]

    while len(rooms) < full_rooms and unassigned:
        room_members = unassigned.pop(0)
        while len(room_members) < room_size and unassigned:
            capacity = room_size - len(room_members)
            candidates = [
                (idx, group, group_delta_score(room_members, group, allow_conflict=False))
                for idx, group in enumerate(unassigned)
                if len(group) <= capacity
            ]
            valid = [(idx, group, score) for idx, group, score in candidates if score is not None]
            if not valid:
                fallback = [
                    (idx, group, group_delta_score(room_members, group, allow_conflict=True))
                    for idx, group in enumerate(unassigned)
                    if len(group) <= capacity
                ]
                if not fallback:
                    break
                idx, group, _score = min(fallback, key=lambda item: item[2] if item[2] is not None else 999999)
                warnings.append(f"{gender}生第 {start_number + len(rooms)} 寝没有完全无冲突组合，已放入最低风险候选并标红提示。")
            else:
                idx, group, _score = min(valid, key=lambda item: item[2] if item[2] is not None else 999999)
            room_members.extend(group)
            unassigned.pop(idx)

        if len(room_members) == room_size:
            room_id = f"{gender}-{start_number + len(rooms):03d}"
            meta = room_meta(room_members)
            rooms.append(
                {
                    "id": room_id,
                    "gender": gender,
                    "students": [s["id"] for s in room_members],
                    "score": meta["score"],
                    "conflicts": meta["conflicts"],
                    "ties": meta["ties"],
                    "anchors": meta["anchors"],
                }
            )
        else:
            unassigned.insert(0, room_members)
            break

    suspended: list[dict[str, Any]] = [student for group in unassigned for student in group]
    return rooms, suspended, warnings


def suspended_advice(suspended: list[dict[str, Any]], gender: str) -> str:
    if not suspended:
        return ""
    names = "、".join(s["name"] for s in suspended)
    for field, label in [
        ("undergradSchool", "本科同校"),
        ("undergradCity", "本科同城"),
        ("origin", "生源同乡"),
    ]:
        buckets: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for student in suspended:
            value = student.get(field)
            if value:
                buckets[value].append(student)
        for value, members in buckets.items():
            if len(members) >= 2:
                tied = "、".join(s["name"] for s in members)
                return f"系统检测到{gender}生余数人员 {tied} 具备{label}（{value}）纽带，建议外调混寝时捆绑安排，便于互相照应。"
    return f"{gender}生余数人员 {names} 进入混寝挂起池；未发现明显同乡/同城纽带，建议优先结合人工备注安排。"


def match_students(students: list[dict[str, Any]], room_size: int) -> dict[str, Any]:
    warnings: list[str] = []
    rooms: list[dict[str, Any]] = []
    suspended_all: list[dict[str, Any]] = []
    room_start = {"男": 101, "女": 201, "未填": 301}

    for gender in sorted({s["gender"] for s in students}, key=lambda x: {"男": 0, "女": 1}.get(x, 9)):
        gender_students = [s for s in students if s["gender"] == gender]
        gender_rooms, suspended, gender_warnings = allocate_gender(
            gender_students, room_size, gender, room_start.get(gender, 301)
        )
        rooms.extend(gender_rooms)
        suspended_all.extend(suspended)
        warnings.extend(gender_warnings)

    id_to_student = {s["id"]: s for s in students}
    for room in rooms:
        members = [id_to_student[student_id] for student_id in room["students"]]
        room.update(room_meta(members))

    advice = []
    for gender in sorted({s["gender"] for s in suspended_all}, key=lambda x: {"男": 0, "女": 1}.get(x, 9)):
        gender_suspended = [s for s in suspended_all if s["gender"] == gender]
        text = suspended_advice(gender_suspended, gender)
        if text:
            advice.append(text)

    return {
        "students": students,
        "rooms": rooms,
        "suspended": [s["id"] for s in suspended_all],
        "warnings": warnings,
        "advice": advice,
        "roomSize": room_size,
        "generatedAt": now_ms(),
    }


def make_sample_rows() -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    official = [
        {"学号": "20260001", "姓名": "张宇", "性别": "男", "户口地": "陕西", "是否本校": "是", "本科毕业单位": "本校", "本科学校所在地": "西安"},
        {"学号": "20260002", "姓名": "李晨", "性别": "男", "户口地": "河南", "是否本校": "否", "本科毕业单位": "西北大学", "本科学校所在地": "西安"},
        {"学号": "20260003", "姓名": "王浩", "性别": "男", "户口地": "湖北", "是否本校": "否", "本科毕业单位": "武汉理工大学", "本科学校所在地": "武汉"},
        {"学号": "20260004", "姓名": "赵明", "性别": "男", "户口地": "湖北", "是否本校": "否", "本科毕业单位": "华中科技大学", "本科学校所在地": "武汉"},
        {"学号": "20260005", "姓名": "陈旭", "性别": "男", "户口地": "山东", "是否本校": "否", "本科毕业单位": "山东大学", "本科学校所在地": "济南"},
        {"学号": "20260006", "姓名": "刘洋", "性别": "男", "户口地": "四川", "是否本校": "否", "本科毕业单位": "四川大学", "本科学校所在地": "成都"},
        {"学号": "20260007", "姓名": "周帆", "性别": "男", "户口地": "浙江", "是否本校": "否", "本科毕业单位": "浙江工业大学", "本科学校所在地": "杭州"},
        {"学号": "20260008", "姓名": "吴迪", "性别": "男", "户口地": "浙江", "是否本校": "否", "本科毕业单位": "杭州电子科技大学", "本科学校所在地": "杭州"},
        {"学号": "20260009", "姓名": "孙航", "性别": "男", "户口地": "广东", "是否本校": "否", "本科毕业单位": "深圳大学", "本科学校所在地": "深圳"},
        {"学号": "20260010", "姓名": "林悦", "性别": "女", "户口地": "江苏", "是否本校": "是", "本科毕业单位": "本校", "本科学校所在地": "南京"},
        {"学号": "20260011", "姓名": "黄琳", "性别": "女", "户口地": "安徽", "是否本校": "否", "本科毕业单位": "南京师范大学", "本科学校所在地": "南京"},
        {"学号": "20260012", "姓名": "郑雪", "性别": "女", "户口地": "湖南", "是否本校": "否", "本科毕业单位": "湖南大学", "本科学校所在地": "长沙"},
        {"学号": "20260013", "姓名": "何婧", "性别": "女", "户口地": "湖南", "是否本校": "否", "本科毕业单位": "中南大学", "本科学校所在地": "长沙"},
        {"学号": "20260014", "姓名": "唐欣", "性别": "女", "户口地": "福建", "是否本校": "否", "本科毕业单位": "厦门大学", "本科学校所在地": "厦门"},
        {"学号": "20260015", "姓名": "罗琪", "性别": "女", "户口地": "四川", "是否本校": "否", "本科毕业单位": "电子科技大学", "本科学校所在地": "成都"},
        {"学号": "20260016", "姓名": "邱雅", "性别": "女", "户口地": "重庆", "是否本校": "否", "本科毕业单位": "西南大学", "本科学校所在地": "重庆"},
    ]
    survey = [
        {"学号": "20260001", "姓名": "张宇", "性别": "男", "意向室友": "李晨20260002", "抽烟": "本人不抽烟，且极度介意室友在寝室抽烟", "作息": "23:00 左右", "打游戏": "偶尔玩游戏", "游戏耐受度": "只要不熬夜就能接受", "噪音": "一般", "卫生": "整洁", "空调温度": "26", "午睡习惯": "偶尔午睡", "社交偏好": "热闹温馨", "业余爱好": "篮球", "饮食习惯": "无特殊", "备注": ""},
        {"学号": "20260002", "姓名": "李晨", "性别": "男", "意向室友": "张宇20260001", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "23:00 左右", "打游戏": "偶尔玩游戏", "游戏耐受度": "只要不熬夜就能接受", "噪音": "一般", "卫生": "整洁", "空调温度": "26", "午睡习惯": "偶尔午睡", "社交偏好": "热闹温馨", "业余爱好": "羽毛球", "饮食习惯": "无特殊", "备注": ""},
        {"学号": "20260003", "姓名": "王浩", "性别": "男", "意向室友": "否，听从学院统一安排", "抽烟": "本人有抽烟习惯", "作息": "24:00 以后", "打游戏": "经常玩游戏(偶尔熬夜开黑/需要连麦开麦)", "游戏耐受度": "完全不介意", "噪音": "不介意", "卫生": "一般", "空调温度": "24", "午睡习惯": "不午睡", "社交偏好": "热闹温馨", "业余爱好": "电竞", "饮食习惯": "微辣", "备注": ""},
        {"学号": "20260004", "姓名": "赵明", "性别": "男", "意向室友": "", "抽烟": "本人有抽烟习惯", "作息": "24:00 以后", "打游戏": "经常玩游戏", "游戏耐受度": "完全不介意", "噪音": "不介意", "卫生": "一般", "空调温度": "24", "午睡习惯": "不午睡", "社交偏好": "热闹温馨", "业余爱好": "音乐", "饮食习惯": "微辣", "备注": ""},
        {"学号": "20260005", "姓名": "陈旭", "性别": "男", "意向室友": "", "抽烟": "本人不抽烟，且极度介意室友在寝室抽烟", "作息": "22:00 以前", "打游戏": "从不玩电子游戏", "游戏耐受度": "比较介意，希望室友在宿舍内不打或极少打游戏", "噪音": "敏感，希望安静", "卫生": "非常整洁", "空调温度": "27", "午睡习惯": "需要午睡", "社交偏好": "边界感", "业余爱好": "阅读", "饮食习惯": "清淡", "备注": "浅睡，比较怕吵"},
        {"学号": "20260006", "姓名": "刘洋", "性别": "男", "意向室友": "", "抽烟": "本人不抽烟，且极度介意室友在寝室抽烟", "作息": "22:00 以前", "打游戏": "从不玩电子游戏", "游戏耐受度": "比较介意", "噪音": "敏感", "卫生": "非常整洁", "空调温度": "27", "午睡习惯": "需要午睡", "社交偏好": "边界感", "业余爱好": "跑步", "饮食习惯": "清淡", "备注": ""},
        {"学号": "20260007", "姓名": "周帆", "性别": "男", "意向室友": "吴迪20260008", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "23:00 左右", "打游戏": "偶尔玩游戏", "游戏耐受度": "只要不熬夜就能接受", "噪音": "一般", "卫生": "一般", "空调温度": "25", "午睡习惯": "灵活", "社交偏好": "均可", "业余爱好": "摄影", "饮食习惯": "无特殊", "备注": ""},
        {"学号": "20260008", "姓名": "吴迪", "性别": "男", "意向室友": "周帆20260007", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "23:00 左右", "打游戏": "偶尔玩游戏", "游戏耐受度": "只要不熬夜就能接受", "噪音": "一般", "卫生": "一般", "空调温度": "25", "午睡习惯": "灵活", "社交偏好": "均可", "业余爱好": "摄影", "饮食习惯": "无特殊", "备注": ""},
        {"学号": "20260010", "姓名": "林悦", "性别": "女", "意向室友": "黄琳20260011", "抽烟": "本人不抽烟，且极度介意室友在寝室抽烟", "作息": "23:00 左右", "打游戏": "从不玩电子游戏", "游戏耐受度": "比较介意", "噪音": "敏感", "卫生": "整洁", "空调温度": "26", "午睡习惯": "需要午睡", "社交偏好": "边界感", "业余爱好": "钢琴", "饮食习惯": "清淡", "备注": ""},
        {"学号": "20260011", "姓名": "黄琳", "性别": "女", "意向室友": "林悦20260010", "抽烟": "本人不抽烟，且极度介意室友在寝室抽烟", "作息": "23:00 左右", "打游戏": "从不玩电子游戏", "游戏耐受度": "比较介意", "噪音": "敏感", "卫生": "整洁", "空调温度": "26", "午睡习惯": "需要午睡", "社交偏好": "边界感", "业余爱好": "画画", "饮食习惯": "清淡", "备注": ""},
        {"学号": "20260012", "姓名": "郑雪", "性别": "女", "意向室友": "何婧20260013", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "24:00 以后", "打游戏": "经常玩游戏", "游戏耐受度": "完全不介意", "噪音": "不介意", "卫生": "一般", "空调温度": "24", "午睡习惯": "不午睡", "社交偏好": "热闹温馨", "业余爱好": "桌游", "饮食习惯": "辣", "备注": ""},
        {"学号": "20260013", "姓名": "何婧", "性别": "女", "意向室友": "郑雪20260012", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "24:00 以后", "打游戏": "经常玩游戏", "游戏耐受度": "完全不介意", "噪音": "不介意", "卫生": "一般", "空调温度": "24", "午睡习惯": "不午睡", "社交偏好": "热闹温馨", "业余爱好": "桌游", "饮食习惯": "辣", "备注": ""},
        {"学号": "20260014", "姓名": "唐欣", "性别": "女", "意向室友": "", "抽烟": "本人不抽烟，且极度介意室友在寝室抽烟", "作息": "22:00 以前", "打游戏": "从不玩电子游戏", "游戏耐受度": "比较介意", "噪音": "敏感", "卫生": "非常整洁", "空调温度": "27", "午睡习惯": "需要午睡", "社交偏好": "边界感", "业余爱好": "阅读", "饮食习惯": "清淡", "备注": "清真饮食，需注意"},
        {"学号": "20260015", "姓名": "罗琪", "性别": "女", "意向室友": "", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "23:00 左右", "打游戏": "偶尔玩游戏", "游戏耐受度": "只要不熬夜就能接受", "噪音": "一般", "卫生": "整洁", "空调温度": "25", "午睡习惯": "灵活", "社交偏好": "均可", "业余爱好": "电影", "饮食习惯": "无特殊", "备注": ""},
        {"学号": "20260016", "姓名": "邱雅", "性别": "女", "意向室友": "", "抽烟": "本人不抽烟，但不介意室友是否抽烟", "作息": "23:00 左右", "打游戏": "偶尔玩游戏", "游戏耐受度": "只要不熬夜就能接受", "噪音": "一般", "卫生": "整洁", "空调温度": "25", "午睡习惯": "灵活", "社交偏好": "均可", "业余爱好": "电影", "饮食习惯": "无特殊", "备注": ""},
    ]
    return official, survey


def rows_to_workbook(rows: list[dict[str, str]], title: str) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    headers = list(rows[0].keys()) if rows else []
    sheet.append(headers)
    for row in rows:
        sheet.append([row.get(header, "") for header in headers])
    style_sheet(sheet)
    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def style_sheet(sheet: Any) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E5F")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2E7")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in sheet.iter_rows():
        for cell in row:
            cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for column in range(1, sheet.max_column + 1):
        letter = get_column_letter(column)
        max_len = 10
        for cell in sheet[letter]:
            max_len = max(max_len, min(36, len(clean_text(cell.value)) + 2))
        sheet.column_dimensions[letter].width = max_len
    sheet.freeze_panes = "A2"


def export_assignments(payload: dict[str, Any]) -> bytes:
    students = {s["id"]: s for s in payload.get("students", [])}
    rooms = payload.get("rooms", [])
    suspended = payload.get("suspended", [])
    workbook = Workbook()
    result = workbook.active
    result.title = "寝室分配结果"
    headers = [
        "宿舍",
        "床位",
        "学号",
        "姓名",
        "性别",
        "生源地",
        "本科院校",
        "本科所在地",
        "抽烟",
        "作息",
        "游戏",
        "噪音",
        "空调",
        "午睡",
        "社交",
        "风险/纽带",
        "备注",
    ]
    result.append(headers)
    for room in rooms:
        room_students = [students.get(student_id) for student_id in room.get("students", [])]
        room_students = [student for student in room_students if student]
        meta = room_meta(room_students)
        room_notes = "；".join(meta["conflicts"] or meta["ties"] or [])
        for bed, student in enumerate(room_students, start=1):
            result.append(
                [
                    room.get("id", ""),
                    bed,
                    student.get("id", ""),
                    student.get("name", ""),
                    student.get("gender", ""),
                    student.get("origin", ""),
                    student.get("undergradSchool", ""),
                    student.get("undergradCity", ""),
                    student.get("smokingLabel", ""),
                    student.get("sleepLabel", ""),
                    student.get("gameLabel", ""),
                    student.get("noiseLabel", ""),
                    student.get("acLabel", ""),
                    student.get("napLabel", ""),
                    student.get("socialLabel", ""),
                    room_notes,
                    student.get("remark", ""),
                ]
            )

    suspended_sheet = workbook.create_sheet("混寝挂起池")
    suspended_sheet.append(headers[2:])
    for student_id in suspended:
        student = students.get(student_id)
        if not student:
            continue
        suspended_sheet.append(
            [
                student.get("id", ""),
                student.get("name", ""),
                student.get("gender", ""),
                student.get("origin", ""),
                student.get("undergradSchool", ""),
                student.get("undergradCity", ""),
                student.get("smokingLabel", ""),
                student.get("sleepLabel", ""),
                student.get("gameLabel", ""),
                student.get("noiseLabel", ""),
                student.get("acLabel", ""),
                student.get("napLabel", ""),
                student.get("socialLabel", ""),
                "混寝/外调优先人工复核",
                student.get("remark", ""),
            ]
        )

    profile = workbook.create_sheet("学生画像")
    profile_headers = [
        "学号",
        "姓名",
        "性别",
        "手机",
        "生源地",
        "是否本校",
        "是否本地",
        "本科院校",
        "本科所在地",
        "备注意向室友",
        "备注回避室友",
        "宿舍要求",
        "抽烟",
        "作息",
        "游戏频率",
        "游戏耐受度",
        "噪音",
        "卫生",
        "空调温度",
        "午睡",
        "社交",
        "爱好",
        "饮食",
        "备注语义标签",
        "备注",
    ]
    profile.append(profile_headers)
    for student in students.values():
        profile.append(
            [
                student.get("id", ""),
                student.get("name", ""),
                student.get("gender", ""),
                student.get("phone", ""),
                student.get("origin", ""),
                "是" if student.get("isHomeSchool") else "否",
                "是" if student.get("isLocal") else "否",
                student.get("undergradSchool", ""),
                student.get("undergradCity", ""),
                "、".join(student.get("remarkRoommates", [])),
                "、".join(student.get("avoidRoommates", [])),
                student.get("roomPreference", ""),
                student.get("smokingLabel", ""),
                student.get("sleepLabel", ""),
                student.get("gameLabel", ""),
                student.get("gameToleranceLabel", ""),
                student.get("noiseLabel", ""),
                student.get("hygieneLabel", ""),
                student.get("acLabel", ""),
                student.get("napLabel", ""),
                student.get("socialLabel", ""),
                student.get("hobbies", ""),
                student.get("diet", ""),
                "、".join(student.get("remarkAI", {}).get("tags", [])),
                student.get("remark", ""),
            ]
        )

    for sheet in workbook.worksheets:
        style_sheet(sheet)
    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def json_response(handler: BaseHTTPRequestHandler, data: Any, status: int = 200) -> None:
    body = json.dumps(data, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def file_response(handler: BaseHTTPRequestHandler, data: bytes, filename: str, content_type: str) -> None:
    handler.send_response(200)
    handler.send_header("Content-Type", content_type)
    handler.send_header("Content-Length", str(len(data)))
    handler.send_header("Content-Disposition", f'attachment; filename="{filename}"')
    handler.end_headers()
    handler.wfile.write(data)


def backup_import_file(data: bytes, filename: str, prefix: str) -> None:
    if not data:
        return
    backup_dir = ROOT / "data" / "last_import"
    backup_dir.mkdir(parents=True, exist_ok=True)
    suffix = Path(filename or "").suffix.lower() or ".xlsx"
    safe_prefix = re.sub(r"[^A-Za-z0-9_-]+", "_", prefix).strip("_") or "import"
    target = backup_dir / f"{safe_prefix}{suffix}"
    target.write_bytes(data)


def parse_multipart_form(handler: BaseHTTPRequestHandler) -> tuple[dict[str, str], dict[str, dict[str, Any]]]:
    content_type = handler.headers.get("Content-Type", "")
    if "multipart/form-data" not in content_type:
        raise ValueError("请求必须使用 multipart/form-data。")
    length = int(handler.headers.get("Content-Length", "0"))
    if length <= 0:
        raise ValueError("上传内容为空。")

    body = handler.rfile.read(length)
    message = email.message_from_bytes(
        f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("utf-8") + body,
        policy=email.policy.default,
    )
    fields: dict[str, str] = {}
    files: dict[str, dict[str, Any]] = {}
    for part in message.iter_parts():
        if part.get_content_disposition() != "form-data":
            continue
        name = part.get_param("name", header="content-disposition")
        if not name:
            continue
        filename = part.get_filename()
        payload = part.get_payload(decode=True) or b""
        if filename is None:
            charset = part.get_content_charset() or "utf-8"
            fields[name] = payload.decode(charset, errors="replace")
        else:
            files[name] = {"filename": filename, "content": payload}
    return fields, files


class DormitoryHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt: str, *args: Any) -> None:
        sys.stderr.write("[%s] %s\n" % (time.strftime("%H:%M:%S"), fmt % args))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        if path == "/api/health":
            json_response(self, {"ok": True, "time": now_ms()})
            return
        if path == "/api/demo":
            official, survey = make_sample_rows()
            students, warnings = merge_students(official, survey)
            result = match_students(students, ROOM_SIZE_DEFAULT)
            result["warnings"] = warnings + result["warnings"]
            json_response(self, result)
            return
        if path == "/api/sample-official.xlsx":
            official, _survey = make_sample_rows()
            file_response(self, rows_to_workbook(official, "官方名单"), "sample_official.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            return
        if path == "/api/sample-survey.xlsx":
            _official, survey = make_sample_rows()
            file_response(self, rows_to_workbook(survey, "问卷汇总"), "sample_survey.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            return

        file_path = ROOT / ("index.html" if path == "/" else path.lstrip("/"))
        resolved = file_path.resolve()
        allowed_static = {".html", ".css", ".js"}
        if (
            not file_path.exists()
            or not file_path.is_file()
            or (ROOT not in resolved.parents)
            or file_path.suffix.lower() not in allowed_static
        ):
            self.send_error(404)
            return
        content = file_path.read_bytes()
        content_type = mimetypes.guess_type(str(file_path))[0] or "application/octet-stream"
        if file_path.suffix == ".js":
            content_type = "application/javascript; charset=utf-8"
        elif file_path.suffix in {".html", ".css"}:
            content_type = f"text/{file_path.suffix[1:]}; charset=utf-8"
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        if file_path.suffix.lower() in {".html", ".css", ".js"}:
            self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(content)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/api/match":
                fields, files = parse_multipart_form(self)
                official_item = files.get("official")
                survey_item = files.get("survey")
                if official_item is None:
                    json_response(self, {"error": "请上传官方新生基本信息表。"}, 400)
                    return
                if survey_item is None:
                    json_response(self, {"error": "请上传问卷星意向表。"}, 400)
                    return
                room_size = int(fields.get("roomSize", str(ROOM_SIZE_DEFAULT)) or ROOM_SIZE_DEFAULT)
                room_size = max(2, min(8, room_size))
                official_filename = official_item.get("filename") or "official.xlsx"
                survey_filename = survey_item.get("filename") or "survey.xlsx"
                official_bytes = official_item.get("content", b"")
                survey_bytes = survey_item.get("content", b"")
                official_rows = read_table(official_bytes, official_filename)
                survey_rows = read_table(survey_bytes, survey_filename)
                backup_import_file(official_bytes, official_filename, "official")
                backup_import_file(survey_bytes, survey_filename, "survey")
                added_maps, updated_maps, changed_schools = update_school_city_map_from_rows(official_rows)
                students, warnings = merge_students(official_rows, survey_rows)
                if added_maps or updated_maps:
                    changed = "、".join(changed_schools[:12])
                    suffix = f"；另有 {len(changed_schools) - 12} 所未列出" if len(changed_schools) > 12 else ""
                    warnings.insert(0, f"已从学生基本信息表补充本科院校所在地映射：新增 {added_maps} 条，修正 {updated_maps} 条（{changed}{suffix}）。")
                result = match_students(students, room_size)
                result["warnings"] = warnings + result["warnings"]
                json_response(self, result)
                return

            if parsed.path == "/api/export":
                length = int(self.headers.get("Content-Length", "0"))
                payload = json.loads(self.rfile.read(length).decode("utf-8"))
                data = export_assignments(payload)
                file_response(
                    self,
                    data,
                    f"dormitory_assignment_{time.strftime('%Y%m%d_%H%M%S')}.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                return

            json_response(self, {"error": "未知接口。"}, 404)
        except Exception as exc:  # noqa: BLE001
            json_response(self, {"error": str(exc)}, 500)


def main() -> None:
    import os
    port = int(os.environ.get("PORT", sys.argv[1] if len(sys.argv) > 1 else 8765))
    host = os.environ.get("HOST", "0.0.0.0")
    server = ThreadingHTTPServer((host, port), DormitoryHandler)
    print(f"新生选寝系统已启动：http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
