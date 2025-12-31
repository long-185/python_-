import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import seaborn as sns
from matplotlib import font_manager
import warnings
warnings.filterwarnings('ignore')

# 设置中文字体
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

# 1. 读取Excel文件
file_path = 'netease_toplist_songs.xlsx'
df = pd.read_excel(file_path, sheet_name='网易云音乐排行榜')

print("=" * 60)
print("数据基本信息：")
print("=" * 60)
print(f"数据形状: {df.shape}")
print(f"列名: {list(df.columns)}")
print("\n前5行数据:")
print(df.head())

# 2. 数据清洗和预处理
print("\n" + "=" * 60)
print("数据清洗和预处理：")
print("=" * 60)

# 检查缺失值
print(f"缺失值统计:\n{df.isnull().sum()}")

# 检查重复值
print(f"\n重复行数: {df.duplicated().sum()}")

# 转换时长列（毫秒到分钟）
df['时长(分钟)'] = df['时长(毫秒)'] / 60000
df['时长(秒)'] = df['时长(毫秒)'] / 1000

# 3. 基本统计分析
print("\n" + "=" * 60)
print("基本统计分析：")
print("=" * 60)

# 数值列的统计描述
print("数值列的统计描述:")
print(df[['时长(秒)', '时长(分钟)', '排名']].describe())

# 4. 数据分析
print("\n" + "=" * 60)
print("数据分析：")
print("=" * 60)

# 4.1 歌曲时长分析
print("1. 歌曲时长分析:")
print(f"最短歌曲: {df.loc[df['时长(秒)'].idxmin(), '歌名']} - {df['时长(秒)'].min():.2f}秒")
print(f"最长歌曲: {df.loc[df['时长(秒)'].idxmax(), '歌名']} - {df['时长(秒)'].max():.2f}秒")
print(f"平均时长: {df['时长(秒)'].mean():.2f}秒 ({df['时长(分钟)'].mean():.2f}分钟)")

# 4.2 歌手分析（统计出现次数）
# 拆分合作歌手
all_singers = []
for singers in df['歌手'].dropna():
    # 处理多种分隔符: /、/、,等
    if '/' in singers:
        all_singers.extend([s.strip() for s in singers.split('/')])
    elif '、' in singers:
        all_singers.extend([s.strip() for s in singers.split('、')])
    elif ',' in singers:
        all_singers.extend([s.strip() for s in singers.split(',')])
    else:
        all_singers.append(singers.strip())

# 统计歌手出现频率
from collections import Counter
singer_counts = Counter(all_singers)

print("\n2. 热门歌手分析:")
print(f"总共有 {len(singer_counts)} 位不同的歌手/组合")
top_10_singers = singer_counts.most_common(10)
print("出现次数最多的前10位歌手:")
for i, (singer, count) in enumerate(top_10_singers, 1):
    print(f"  {i}. {singer}: {count}次")

# 4.3 专辑分析
print("\n3. 专辑分析:")
album_counts = df['专辑'].value_counts()
print(f"总共有 {len(album_counts)} 张不同的专辑")
print("包含歌曲最多的前5张专辑:")
for i, (album, count) in enumerate(album_counts.head(5).items(), 1):
    print(f"  {i}. 《{album}》: {count}首")

# 5. 数据可视化
print("\n" + "=" * 60)
print("正在生成可视化图表...")
print("=" * 60)

# 创建多图展示
fig = plt.figure(figsize=(20, 16))

# 5.1 歌曲时长分布直方图
ax1 = plt.subplot(3, 3, 1)
plt.hist(df['时长(秒)'], bins=20, edgecolor='black', alpha=0.7, color='skyblue')
plt.title('歌曲时长分布', fontsize=14, fontweight='bold')
plt.xlabel('时长(秒)', fontsize=12)
plt.ylabel('歌曲数量', fontsize=12)
plt.grid(True, alpha=0.3)

# 添加平均线
avg_duration = df['时长(秒)'].mean()
plt.axvline(avg_duration, color='red', linestyle='--', linewidth=2, label=f'平均时长: {avg_duration:.1f}秒')
plt.legend()

# 5.2 热门歌手TOP10条形图
ax2 = plt.subplot(3, 3, 2)
top_singers_df = pd.DataFrame(top_10_singers, columns=['歌手', '歌曲数量'])
bars = plt.barh(range(len(top_singers_df)), top_singers_df['歌曲数量'], color='lightcoral')
plt.yticks(range(len(top_singers_df)), top_singers_df['歌手'])
plt.title('热门歌手TOP10', fontsize=14, fontweight='bold')
plt.xlabel('歌曲数量', fontsize=12)

# 在条形上添加数值
for i, bar in enumerate(bars):
    width = bar.get_width()
    plt.text(width + 0.1, bar.get_y() + bar.get_height()/2,
             f'{int(width)}', ha='left', va='center', fontsize=10)

# 5.3 歌曲时长箱线图
ax3 = plt.subplot(3, 3, 3)
plt.boxplot(df['时长(秒)'], vert=False, patch_artist=True,
           boxprops=dict(facecolor='lightgreen'))
plt.title('歌曲时长箱线图', fontsize=14, fontweight='bold')
plt.xlabel('时长(秒)', fontsize=12)

# 添加统计信息
q1 = df['时长(秒)'].quantile(0.25)
median = df['时长(秒)'].median()
q3 = df['时长(秒)'].quantile(0.75)
plt.text(1.1, 1.05, f'中位数: {median:.1f}秒\nQ1: {q1:.1f}秒\nQ3: {q3:.1f}秒',
         transform=ax3.transAxes, fontsize=10,
         bbox=dict(boxstyle="round,pad=0.3", facecolor="white", alpha=0.8))

# 5.4 排名与时长关系散点图
ax4 = plt.subplot(3, 3, 4)
scatter = plt.scatter(df['排名'], df['时长(秒)'],
                     c=df['排名'], cmap='viridis',
                     alpha=0.7, s=50, edgecolor='black')
plt.title('排名与歌曲时长关系', fontsize=14, fontweight='bold')
plt.xlabel('排名', fontsize=12)
plt.ylabel('时长(秒)', fontsize=12)
plt.colorbar(scatter, label='排名')
plt.grid(True, alpha=0.3)

# 5.5 歌曲时长分布密度图
ax5 = plt.subplot(3, 3, 5)
sns.kdeplot(df['时长(秒)'], fill=True, color='purple', alpha=0.5, linewidth=2)
plt.title('歌曲时长密度分布', fontsize=14, fontweight='bold')
plt.xlabel('时长(秒)', fontsize=12)
plt.ylabel('密度', fontsize=12)
plt.grid(True, alpha=0.3)

# 5.6 专辑歌曲数量TOP10
ax6 = plt.subplot(3, 3, 6)
top_albums = album_counts.head(10)
bars = plt.barh(range(len(top_albums)), top_albums.values, color='gold')
plt.yticks(range(len(top_albums)), [str(album)[:20] + '...' if len(str(album)) > 20 else str(album)
                                   for album in top_albums.index])
plt.title('专辑歌曲数量TOP10', fontsize=14, fontweight='bold')
plt.xlabel('歌曲数量', fontsize=12)

# 在条形上添加数值
for i, bar in enumerate(bars):
    width = bar.get_width()
    plt.text(width + 0.1, bar.get_y() + bar.get_height()/2,
             f'{int(width)}', ha='left', va='center', fontsize=9)

# 5.7 歌曲时长区间分布
ax7 = plt.subplot(3, 3, 7)
# 将歌曲按时长分组
bins = [0, 120, 180, 240, 300, 600]  # 0-2分钟, 2-3分钟, 3-4分钟, 4-5分钟, 5-10分钟
labels = ['<2分钟', '2-3分钟', '3-4分钟', '4-5分钟', '>5分钟']
df['时长区间'] = pd.cut(df['时长(秒)'], bins=bins, labels=labels, right=False)
duration_counts = df['时长区间'].value_counts().sort_index()

colors = plt.cm.Set3(np.linspace(0, 1, len(duration_counts)))
bars = plt.bar(range(len(duration_counts)), duration_counts.values, color=colors)
plt.xticks(range(len(duration_counts)), duration_counts.index, rotation=45)
plt.title('歌曲时长区间分布', fontsize=14, fontweight='bold')
plt.xlabel('时长区间', fontsize=12)
plt.ylabel('歌曲数量', fontsize=12)

# 在条形上添加百分比
total = len(df)
for i, bar in enumerate(bars):
    height = bar.get_height()
    percentage = (height / total) * 100
    plt.text(bar.get_x() + bar.get_width()/2, height + 0.5,
             f'{height}\n({percentage:.1f}%)', ha='center', va='bottom', fontsize=10)

# 5.8 歌手歌曲数量分布（所有歌手）
ax8 = plt.subplot(3, 3, 8)
# 统计不同歌曲数量的歌手分布
singer_count_dist = pd.Series(list(singer_counts.values())).value_counts().sort_index()
plt.bar(singer_count_dist.index, singer_count_dist.values, color='lightblue')
plt.title('歌手歌曲数量分布', fontsize=14, fontweight='bold')
plt.xlabel('歌曲数量', fontsize=12)
plt.ylabel('歌手人数', fontsize=12)
plt.grid(True, alpha=0.3, axis='y')

# 5.9 歌曲发布状态分析（虽然都是0，但保留此图）
ax9 = plt.subplot(3, 3, 9)
status_counts = df['发布状态'].value_counts()
colors = ['green' if status == 0 else 'gray' for status in status_counts.index]
plt.pie(status_counts.values, labels=[f'状态{status}' for status in status_counts.index],
        autopct='%1.1f%%', colors=colors, startangle=90)
plt.title('歌曲发布状态分布', fontsize=14, fontweight='bold')

# 调整布局
plt.suptitle('网易云音乐排行榜数据分析', fontsize=20, fontweight='bold', y=1.02)
plt.tight_layout()
plt.savefig('netease_toplist_analysis.png', dpi=300, bbox_inches='tight')
plt.show()

# 6. 生成数据分析报告
print("\n" + "=" * 60)
print("数据分析报告总结：")
print("=" * 60)

print(f"1. 数据集包含 {len(df)} 首歌曲，来自 {len(singer_counts)} 位不同的歌手/组合。")
print(f"2. 歌曲平均时长为 {df['时长(秒)'].mean():.1f} 秒 ({df['时长(分钟)'].mean():.2f} 分钟)。")
print(f"3. 时长最短的歌曲是: '{df.loc[df['时长(秒)'].idxmin(), '歌名']}' ({df['时长(秒)'].min():.1f}秒)")
print(f"4. 时长最长的歌曲是: '{df.loc[df['时长(秒)'].idxmax(), '歌名']}' ({df['时长(秒)'].max():.1f}秒)")
print(f"5. 最活跃的歌手是: '{top_10_singers[0][0]}'，有 {top_10_singers[0][1]} 首歌曲上榜。")
print(f"6. 最受欢迎的专辑是: '{album_counts.index[0]}'，包含 {album_counts.iloc[0]} 首上榜歌曲。")
print(f"7. 大多数歌曲 ({duration_counts.idxmax()}) 集中在 {duration_counts.max()} 首。")

# 计算歌曲时长的四分位数
q1 = df['时长(秒)'].quantile(0.25)
median = df['时长(秒)'].median()
q3 = df['时长(秒)'].quantile(0.75)
print(f"8. 歌曲时长分布:")
print(f"   - 25%的歌曲短于 {q1:.1f} 秒")
print(f"   - 50%的歌曲短于 {median:.1f} 秒")
print(f"   - 75%的歌曲短于 {q3:.1f} 秒")

# 检查是否有异常值
iqr = q3 - q1
lower_bound = q1 - 1.5 * iqr
upper_bound = q3 + 1.5 * iqr
outliers = df[(df['时长(秒)'] < lower_bound) | (df['时长(秒)'] > upper_bound)]
print(f"9. 发现 {len(outliers)} 首时长异常值的歌曲:")
if len(outliers) > 0:
    for idx, row in outliers.iterrows():
        print(f"   - '{row['歌名']}' ({row['歌手']}): {row['时长(秒)']:.1f}秒")

print("\n" + "=" * 60)
print("分析完成！图表已保存为 'netease_toplist_analysis.png'")
print("=" * 60)

# 保存处理后的数据到新的Excel文件
output_file = 'netease_toplist_processed.xlsx'
df.to_excel(output_file, index=False)
print(f"\n处理后的数据已保存到: {output_file}")

# 显示数据前几行
print("\n处理后的数据前5行:")
print(df[['排名', '歌名', '歌手', '时长(分钟)', '专辑']].head())