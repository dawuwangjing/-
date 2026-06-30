import json
import re
import requests
from openpyxl import Workbook
from typing import Dict, List

# 规则化技能提取
SKILL_GROUPS = {
    "基础": ["Python", "Java", "Scala", "SQL", "Shell"],
    "框架": ["Hadoop", "Spark", "Flink", "Kafka", "Hive"],
    "数据库": ["MySQL", "PostgreSQL", "Oracle", "SQL Server", "MongoDB", "Redis"],
    "基础设施": ["Docker", "Kubernetes", "Airflow", "AWS", "Cloud"],
    "分析工具": ["SQL", "Excel", "Python", "R", "SPSS"],
    "数据可视化": ["Tableau", "PowerBI", "FineReport", "Matplotlib", "Echarts"],
    "机器学习框架": ["PyTorch", "TensorFlow", "Scikit-learn"],
    "模型应用能力": ["特征工程", "模型评估", "参数调优", "预测建模"],
    "沟通交流能力": ["沟通", "表达", "协作", "汇报"],
    "其他能力": ["优化", "行业规范", "常用软件", "相关接口", "编写脚本", "金融", "自动化", "调优", "绘图"],
}

url = "https://yiqifu.baidu.com/g/aqc/joblist/"
parameters = "getDataAjax?q=%E6%95%B0%E6%8D%AE%E5%B8%88&page={page}&district=100000&salaryrange="
detail_url = "https://yiqifu.baidu.com/g/aqc/jobDetailAjax"
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Referer": "https://yiqifu.baidu.com/g/aqc/joblist/",
    "Accept": "application/json, text/plain, */*",
    "X-Requested-With": "XMLHttpRequest",
}
job_pattern = re.compile(
    r'"jobName":"(?P<jobName>.*?)".*?'
    r'"salary":"(?P<salary>.*?)".*?'
    r'"company":"(?P<company>.*?)".*?'
    r'"city":"(?P<city>.*?)".*?'
    r'"edu":"(?P<edu>.*?)".*?'
    r'"exp":"(?P<exp>.*?)".*?'
    r'"source":"(?P<source>.*?)".*?'
    r'"jobId":"(?P<jobid>.*?)".*?'
    r'"bid":"(?P<bid>.*?)".*?'
    r'"jumpUrl":"(?P<jumpUrl>.*?)"',
    re.S,
)


def clean_text(value: str) -> str:
    value = value.replace('\\u003c', '<').replace('\\u003e', '>').replace('\\/', '/')
    return re.sub(r'<[^>]+>', '', value).strip()


def extract_keywords(desc: str) -> List[str]:
    matched: List[str] = []
    desc_lower = desc.lower()
    for group in SKILL_GROUPS.values():
        for keyword in group:
            if keyword.lower() in desc_lower and keyword not in matched:
                matched.append(keyword)
    return matched


def fetch_job_detail(jobid: str, bid: str) -> Dict[str, str]:
    response = requests.get(detail_url, headers=headers, params={"jobId": jobid, "bid": bid}, timeout=10)
    response.raise_for_status()
    payload = response.json()
    data = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(data, dict):
        data = {}
    company_info = data.get("companyInfo") if isinstance(data, dict) else None
    if not isinstance(company_info, dict):
        company_info = {}

    return {
        "desc": clean_text(data.get("desc", "")),
        "companyIndustry": clean_text(company_info.get("industry", "")),
        "companyName": clean_text(company_info.get("name", "")),
        "district": clean_text(data.get("district", "")),
        "education": clean_text(data.get("education", "")),
        "experience": clean_text(data.get("experience", "")),
        "salary": clean_text(data.get("salary", "")),
        "startDate": clean_text(data.get("startDate", "")),
        "urlPc": clean_text(data.get("urlPc", "")),
        "urlMobile": clean_text(data.get("urlMobile", "")),
    }


first_response = requests.get(url + parameters.format(page=1), headers=headers, timeout=10)
first_response.raise_for_status()
first_text = first_response.text
page_count_match = re.search(r'"pageCount":(\d+)', first_text)
page_count = int(page_count_match.group(1)) if page_count_match else 1

records: List[Dict[str, str]] = []
for page in range(1, page_count + 1):
    response = requests.get(url + parameters.format(page=page), headers=headers, timeout=10)
    response.raise_for_status()
    text = response.text
    for match in job_pattern.finditer(text):
        jobid = clean_text(match.group('jobid'))
        bid = clean_text(match.group('bid'))
        try:
            detail = fetch_job_detail(jobid, bid)
        except requests.RequestException as exc:
            print(f"详情获取失败 jobId={jobid} bid={bid}: {exc}")
            detail = {
                "desc": "",
                "companyIndustry": "",
                "companyName": "",
                "district": "",
                "education": "",
                "experience": "",
                "salary": "",
                "startDate": "",
                "urlPc": "",
                "urlMobile": "",
            }

        desc = detail.get("desc", "")
        keyword_list = extract_keywords(desc)
        keyword_desc = ", ".join(keyword_list)
        records.append({
            'jobName': clean_text(match.group('jobName')),
            'city': clean_text(match.group('city')),
            'company': clean_text(match.group('company')),
            'salary': clean_text(match.group('salary')) or detail.get('salary', ""),
            'edu': clean_text(match.group('edu')) or detail.get('education', ""),
            'exp': clean_text(match.group('exp')) or detail.get('experience', ""),
            'source': clean_text(match.group('source')),
            'jumpUrl': clean_text(match.group('jumpUrl')),
            'bid': bid,
            'jobid': jobid,
            'companyIndustry': detail.get('companyIndustry', ""),
            'detailDesc': keyword_desc,
        })

workbook = Workbook()
worksheet = workbook.active
worksheet.title = '岗位信息'
worksheet.append([
    '编号',
    '岗位名称',
    '城市',
    '公司',
    '薪酬',
    '学历要求',
    '经验要求',
    '公司行业',
    '岗位描述',
])

for index, item in enumerate(records, start=1):
    worksheet.append([
        index,
        item['jobName'],
        item['city'],
        item['company'],
        item['salary'],
        item['edu'],
        item['exp'],
        item['companyIndustry'],
        item['detailDesc'],
    ])

output_path = 'jobs.xlsx'
workbook.save(output_path)
print(f'共提取 {len(records)} 条岗位信息，已保存到 {output_path}')

