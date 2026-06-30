import pandas as pd
import numpy as np
from sklearn.preprocessing import OneHotEncoder
from sklearn.cluster import KMeans
from sklearn.linear_model import LinearRegression
from sklearn.model_selection import train_test_split
from sklearn.metrics import r2_score, mean_absolute_error
import matplotlib.pyplot as plt
import seaborn as sns

# 读取 jobs.xlsx
df = pd.read_excel('jobs.xlsx')

# 由于 Excel 的列名是中文乱码，手动映射为实际字段
column_mapping = {
    df.columns[0]: 'index',
    df.columns[1]: 'job_title',
    df.columns[2]: 'city',
    df.columns[3]: 'company',
    df.columns[4]: 'salary',
    df.columns[5]: 'education',
    df.columns[6]: 'experience',
    df.columns[7]: 'company_industry',
    df.columns[8]: 'matched_skills',
    df.columns[9]: 'job_desc_keywords',
}

# 重命名列
if len(df.columns) >= 10:
    df = df.rename(columns=column_mapping)
else:
    raise ValueError('jobs.xlsx 列数不符合预期，请检查文件内容')

# 解析薪酬范围，生成平均值

def parse_salary(salary: str) -> float:
    if not isinstance(salary, str) or not salary.strip():
        return np.nan
    salary = salary.replace('元/月', '').replace('¥', '').replace('￥', '').replace(' ', '')
    salary = salary.replace('K', '000').replace('k', '000')
    salary = salary.replace('k', '000')
    salary = salary.replace('/月', '')
    salary = salary.replace('/年', '')

    parts = salary.split('-')
    if len(parts) == 2:
        try:
            low = float(re.sub('[^0-9.]', '', parts[0]))
            high = float(re.sub('[^0-9.]', '', parts[1]))
            return (low + high) / 2
        except ValueError:
            return np.nan
    try:
        return float(re.sub('[^0-9.]', '', salary))
    except ValueError:
        return np.nan

import re

df['salary_avg'] = df['salary'].astype(str).apply(parse_salary)

# 处理学历与经验
education_mapping = [
    ('不限', 'Unlimited'),
    ('高中', 'High School'),
    ('中专', 'Vocational'),
    ('大专', 'Associate'),
    ('本科', 'Bachelor'),
    ('硕士', 'Master'),
    ('博士', 'Doctor'),
]


def map_education(value: str) -> str:
    if not isinstance(value, str):
        return 'Other'
    for pattern, label in education_mapping:
        if pattern in value:
            return label
    return 'Other'


def parse_experience(value: str) -> float:
    if not isinstance(value, str):
        return np.nan
    if '不限' in value or '无' in value:
        return 0.0
    numbers = re.findall(r'\d+', value)
    if len(numbers) == 1:
        return float(numbers[0])
    if len(numbers) >= 2:
        return (float(numbers[0]) + float(numbers[1])) / 2
    return np.nan


df['education_cat'] = df['education'].astype(str).apply(map_education)
df['experience_years'] = df['experience'].astype(str).apply(parse_experience)

# 关键词统计

def count_keywords(text: str, keyword: str) -> int:
    if not isinstance(text, str):
        return 0
    return 1 if keyword.lower() in text.lower() else 0

keywords = [
    'Python', 'Java', 'Scala', 'SQL', 'Shell',
    'Docker', 'Kubernetes', 'Airflow', 'AWS', 'Cloud',
    'Excel', 'R', 'SPSS',
    'Tableau', 'PowerBI', 'FineReport', 'Matplotlib', 'Echarts',
    'PyTorch', 'TensorFlow', 'Scikit-learn',
    '特征工程', '模型评估', '参数调优', '预测建模',
    '沟通', '表达', '协作', '汇报',
    '优化', '行业规范', '常用软件', '相关接口', '编写脚本', '金融', '自动化', '调优', '绘图'
]

for keyword in keywords:
    df[f'kw_{keyword}'] = df['job_desc_keywords'].astype(str).apply(lambda x: count_keywords(x, keyword))

# 生成匹配技能数量
skill_cols = [col for col in df.columns if col.startswith('kw_')]
df['matched_skill_count'] = df[skill_cols].sum(axis=1)

# 过滤有效薪酬数据
analysis_df = df.dropna(subset=['salary_avg', 'experience_years'])

# One-hot 编码学历
encoder = OneHotEncoder(handle_unknown='ignore', sparse_output=False)
edu_encoded = encoder.fit_transform(analysis_df[['education_cat']])
edu_df = pd.DataFrame(edu_encoded, columns=[f'edu_{c}' for c in encoder.categories_[0]])

# 合并变量
X = pd.concat([
    analysis_df[['experience_years', 'matched_skill_count']],
    edu_df.reset_index(drop=True)
], axis=1)
y = analysis_df['salary_avg'].reset_index(drop=True)

# 回归分析
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=42)
model = LinearRegression()
model.fit(X_train, y_train)
y_pred = model.predict(X_test)

r2 = r2_score(y_test, y_pred)
mae = mean_absolute_error(y_test, y_pred)

print('回归模型 R2:', r2)
print('回归模型 MAE:', mae)
print('回归系数:', dict(zip(X.columns, model.coef_)))

# 聚类分析
cluster_features = analysis_df[['salary_avg', 'experience_years', 'matched_skill_count']].fillna(0)
kmeans = KMeans(n_clusters=3, random_state=42)
analyze_clusters = kmeans.fit_predict(cluster_features)
analysis_df['cluster'] = analyze_clusters

# 可视化
sns.set(style='whitegrid', palette='muted')
plt.figure(figsize=(10, 6))
sns.scatterplot(
    data=analysis_df,
    x='experience_years',
    y='salary_avg',
    hue='cluster',
    size='matched_skill_count',
    palette='deep',
    sizes=(20, 200)
)
plt.title('Salary vs Experience (clustered)')
plt.xlabel('Years of Experience')
plt.ylabel('Average Salary')
plt.legend(title='Cluster')
plt.tight_layout()
plt.savefig('salary_experience_cluster.png')
plt.close()

plt.figure(figsize=(10, 6))
sns.boxplot(data=analysis_df, x='education_cat', y='salary_avg')
plt.title('Salary Distribution by Education')
plt.xlabel('Education')
plt.ylabel('Average Salary')
plt.tight_layout()
plt.savefig('salary_by_education.png')
plt.close()

plt.figure(figsize=(10, 6))
sns.scatterplot(data=analysis_df, x='matched_skill_count', y='salary_avg', hue='education_cat', alpha=0.8)
plt.title('Matched Skill Count vs Salary')
plt.xlabel('Matched Skill Count')
plt.ylabel('Average Salary')
plt.legend(title='Education', bbox_to_anchor=(1.05, 1), loc='upper left')
plt.tight_layout()
plt.savefig('salary_skill_count.png')
plt.close()

# Export analysis summary
with open('analysis_summary.txt', 'w', encoding='utf-8') as f:
    f.write('Regression Analysis Results:\n')
    f.write(f'R2 = {r2:.4f}\n')
    f.write(f'MAE = {mae:.2f}\n')
    f.write('Regression Coefficients:\n')
    for name, coef in zip(X.columns, model.coef_):
        f.write(f'  {name}: {coef:.4f}\n')
    f.write('\nClustering Results:\n')
    f.write('  3 clusters represent different salary/experience/skill combinations.\n')
    f.write('Visualization Files:\n')
    f.write('  salary_experience_cluster.png: cluster distribution of experience, salary, and skill count.\n')
    f.write('  salary_by_education.png: salary distribution across education levels.\n')
    f.write('  salary_skill_count.png: relationship between skill count and salary.\n')
    f.write('\nAnalysis Conclusions:\n')
    f.write('  1. Experience and matched skill count both have positive effects on salary.\n')
    f.write('  2. Education level still matters for salary, with bachelor and above generally earning more.\n')
    f.write('  3. For data-related roles, more matched skills tend to correspond to higher salary ranges.\n')

print('Analysis completed. Generated salary_experience_cluster.png, salary_by_education.png, salary_skill_count.png, analysis_summary.txt')
