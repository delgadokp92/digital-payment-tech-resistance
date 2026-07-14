"""
Export BERTopic theme distribution as a horizontal bar chart PNG.
Uses theme_summary.csv (already generated) rather than re-running BERTopic.
Output: results/bertopic_themes.png
"""
import sys
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
CSV  = BASE / 'results' / 'theme_summary.csv'
OUT  = BASE / 'results' / 'bertopic_themes.png'

df = pd.read_csv(CSV)

# Order by sentence count descending
df = df.sort_values('Sentences (n)', ascending=True)

themes   = df['Theme'].tolist()
sents    = df['Sentences (n)'].tolist()
papers   = df['Papers (primary)'].tolist()

fig, ax = plt.subplots(figsize=(9, 5.5))

colors_sent  = '#4A90D9'
colors_paper = '#F5A623'

bars1 = ax.barh(themes, sents,  height=0.4, align='center',
                color=colors_sent,  label='Sentences (n)', zorder=3)
bars2 = ax.barh(themes, papers, height=0.4, align='edge',
                color=colors_paper, label='Papers (primary)', zorder=3)

# Value labels
for bar in bars1:
    w = bar.get_width()
    ax.text(w + 1.5, bar.get_y() + bar.get_height() / 2,
            str(int(w)), va='center', ha='left', fontsize=8.5, color='#333333')

for bar in bars2:
    w = bar.get_width()
    if w > 0:
        ax.text(w + 1.5, bar.get_y() + bar.get_height(),
                str(int(w)), va='center', ha='left', fontsize=8.5, color='#333333')

ax.set_xlabel('Count', fontsize=10)
ax.set_title('BERTopic Theme Distribution across 52 Papers (454 Sentences)',
             fontsize=11, pad=12)
ax.legend(handles=[
    mpatches.Patch(color=colors_sent,  label='Sentences (n)'),
    mpatches.Patch(color=colors_paper, label='Papers (primary topic)'),
], fontsize=9, loc='lower right')

ax.set_xlim(0, max(sents) * 1.15)
ax.grid(axis='x', linestyle='--', alpha=0.4, zorder=0)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
ax.tick_params(axis='y', labelsize=9)

plt.tight_layout()
plt.savefig(OUT, dpi=300, bbox_inches='tight')
print(f"Saved: {OUT.name}")
