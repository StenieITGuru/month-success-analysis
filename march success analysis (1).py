#!/usr/bin/env python
# coding: utf-8

# In[1]:


import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns


# In[2]:


df=pd.read_csv('March_1_31h_to_7th_April_daily_transactions.csv', low_memory=False)


# In[3]:


df.head()


# In[4]:


df.tail()


# In[5]:


df.columns


# In[6]:


df['reversal_status'].value_counts()


# In[7]:


status_counts = df['reversal_status'].value_counts(dropna=False)
print(status_counts)


# In[8]:


status_counts = df['transaction_status'].value_counts()
print("Transaction Status Counts:\n", status_counts)


# In[9]:


net_success_df = df[
    (df['transaction_status'] == 'SUCCESS') &
    (df['reversal_status'] != 'NOT REVERSED')
]

total_net_success = len(net_success_df)

print(f"Total Net Successful Transactions: {total_net_success}")

total_transactions = len(df)
net_success_rate = (total_net_success / total_transactions) * 100
print(f"Net Success Rate: {net_success_rate:.2f}%")


# In[10]:


total_txn = len(df)
success_count =df[df['transaction_status'].str.upper() == 'SUCCESS'].shape[0]
failed_count = df[df['transaction_status'].str.upper() == 'FAILED'].shape[0]
reversed_count = df[df['reversal_status'].str.upper() == 'REVERSED'].shape[0]

success_rate = success_count / total_txn * 100
failed_rate = failed_count / total_txn * 100
reversal_rate = reversed_count / total_txn * 100

print(f"Success Rate: {success_rate:.3f}%")
print(f"Failed Rate: {failed_rate:.3f}%")
print(f"Reversal Rate: {reversal_rate:.3f}%")
print("Total transactions:", total_txn)


# In[11]:


daily_total = df.groupby('transaction_date').size().reset_index(name='total_transactions')


# In[12]:


daily_failed = df[df['transaction_status'] == 'FAILED'] \
                .groupby('transaction_date') \
                .size() \
                .reset_index(name='failed_transactions')


# In[13]:


daily_summary = pd.merge(daily_total, daily_failed, on='transaction_date', how='left')
daily_summary['failed_transactions'] = daily_summary['failed_transactions'].fillna(0)


# In[14]:


daily_summary['failure_rate_%'] = (
    daily_summary['failed_transactions'] /
    daily_summary['total_transactions']
) * 100


# In[15]:


daily_summary = daily_summary.sort_values('transaction_date')
daily_summary.head(38)


# In[16]:


daily_summary.to_excel('march_daily_failure_rates.xlsx', index=False)


# In[17]:


failed_accounts_df = df[df['transaction_status'].str.upper() == 'FAILED'].copy()

columns_to_export = [
    'transaction_date', 'account_number', 'account_name', 'debit',
    'from_channel', 'to_channel', 'provider',
    'transaction_status', 'reversal_status', 'product_type', 'transaction_type'
]

failed_accounts_report = failed_accounts_df[columns_to_export]

failed_accounts_report.to_excel('March_failed_transaction_accounts.xlsx', index=False)
print("March failed accounts exported successfully to March_failed_accounts.xlsx")


# In[18]:


with pd.ExcelWriter('March_failed_transactions_daily.xlsx') as writer:
    for day, data in failed_accounts_df.groupby('transaction_date'):
        data['account_number'] = data['account_number'].astype(str)
        data = data.sort_values('account_number')
        sheet_name = str(day)
        data.to_excel(writer, sheet_name=sheet_name[:31], index=False)


# In[19]:


df['initiation_time'] = pd.to_datetime(df['initiation_time'], errors='coerce')


# In[20]:


df['hour'] = df['initiation_time'].dt.hour


# In[21]:


hourly_volume = df.groupby('hour').size().reset_index(name='transactions')
hourly_volume = hourly_volume.sort_values('hour')

hourly_volume


# In[22]:


hourly_summary = df.groupby([df['initiation_time'].dt.date, 'hour']).agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.str.upper() == 'FAILED').sum())
).reset_index()

hourly_summary['failure_rate_%'] = (hourly_summary['failed_transactions'] / hourly_summary['total_transactions']) * 100

hourly_summary.rename(columns={'transaction_date': 'date'}, inplace=True)

hourly_summary.head(10)


# In[23]:


hourly_summary = df.groupby('hour').agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.str.upper() == 'FAILED').sum())
).reset_index()


# In[24]:


hourly_summary['failure_rate_%'] = (
    hourly_summary['failed_transactions'] /
    hourly_summary['total_transactions']
) * 100


# In[25]:


hourly_summary = hourly_summary.sort_values('hour')


# In[26]:


hourly_summary


# In[27]:


df['revenue'] = df['charge_amount'].fillna(0) + df['collection_charge_amount'].fillna(0)


# In[28]:


df['revenue'].sum()


# In[29]:


df.groupby('transaction_status')['revenue'].sum()


# In[30]:


status_counts = df['transaction_status'].value_counts(dropna=False)
print(status_counts)


# In[31]:


total_txn = len(df)

success_rate = (df['transaction_status'] == 'SUCCESS').sum() / total_txn * 100
failed_rate = (df['transaction_status'] == 'FAILED').sum() / total_txn * 100
processing_rate = (df['transaction_status'] == 'PROCESSING').sum() / total_txn * 100


# In[32]:


daily_txn = df.groupby('transaction_date').size().reset_index(name='transactions')


# In[33]:


daily_txn


# In[34]:


channel_failure = df[df['transaction_status'] == 'FAILED'] \
    .groupby('to_channel') \
    .size() \
    .reset_index(name='failed_transactions') \
    .sort_values(by='failed_transactions', ascending=False)

channel_failure


# In[35]:


channel_total = df.groupby('to_channel').size().reset_index(name='total_transactions')

channel_analysis = channel_total.merge(channel_failure, on='to_channel', how='left')
channel_analysis['failed_transactions'] = channel_analysis['failed_transactions'].fillna(0)

channel_analysis['failure_rate_%'] = (
    channel_analysis['failed_transactions'] /
    channel_analysis['total_transactions'] * 100
)

channel_analysis.sort_values(by='failure_rate_%', ascending=False)


# In[36]:


plt.figure(figsize=(14,7))
plt.plot(
    hourly_summary['hour'], 
    hourly_summary['failure_rate_%'], 
    marker='o', 
    linestyle='-', 
    color='red',
    label='Hourly Failure Rate (%)'
)

for x, y in zip(hourly_summary['hour'], hourly_summary['failure_rate_%']):
    plt.text(
        x, 
        y,  
        f"{y:.2f}%", 
        ha='center', 
        fontsize=9
    )

plt.title('Hourly Transaction Failure Rate - March', fontsize=16)
plt.xlabel('Hour of Day', fontsize=12)
plt.ylabel('Failure Rate (%)', fontsize=12)
plt.xticks(range(0,24))  
plt.grid(True, linestyle='--', alpha=0.5)
plt.legend()
plt.tight_layout()
plt.show()


# In[37]:


daily_summary['transaction_date'] = pd.to_datetime(daily_summary['transaction_date'], errors='coerce')
daily_summary = daily_summary.dropna(subset=['transaction_date'])

daily_summary['weekday'] = daily_summary['transaction_date'].dt.day_name()


plt.figure(figsize=(15,7))
plt.plot(
    daily_summary['transaction_date'], 
    daily_summary['failure_rate_%'], 
    marker='o', 
    linestyle='-', 
    color='blue', 
    label='Daily Failure Rate (%)'
)

for idx, row in daily_summary.iterrows():
    if row['weekday'] in ['Saturday', 'Sunday']:
        plt.axvspan(
            row['transaction_date'] - pd.Timedelta(hours=12),
            row['transaction_date'] + pd.Timedelta(hours=12),
            color='orange', alpha=0.2
        )

for x, y in zip(daily_summary['transaction_date'], daily_summary['failure_rate_%']):
    plt.text(x, y + 0.002, f"{y:.2f}%", ha='center', fontsize=8)

plt.xticks(daily_summary['transaction_date'], [d.strftime('%d-%b') for d in daily_summary['transaction_date']], rotation=45)

plt.title('Daily Transaction Failure Rate - March', fontsize=16)
plt.xlabel('Date', fontsize=12)
plt.ylabel('Failure Rate (%)', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.5)
plt.legend()
plt.tight_layout()
plt.show()


# In[38]:


daily_summary['transaction_date'] = pd.to_datetime(daily_summary['transaction_date'])


# In[39]:


fig, ax1 = plt.subplots(figsize=(15,7))

ax1.plot(daily_summary['transaction_date'], daily_summary['total_transactions'], color='blue', marker='o', label='Total Transactions')
ax1.set_xlabel('Date')
ax1.set_ylabel('Total Transactions', color='blue')
ax1.tick_params(axis='y', labelcolor='blue')

ax2 = ax1.twinx()
ax2.plot(daily_summary['transaction_date'], daily_summary['failure_rate_%'], color='red', marker='x', linestyle='--', label='Failure Rate (%)')
ax2.set_ylabel('Failure Rate (%)', color='red')
ax2.tick_params(axis='y', labelcolor='red')

plt.title('Daily Transaction Volume & Failure Rate – March 2026')
ax1.set_xticks(daily_summary['transaction_date'])
ax1.set_xticklabels(daily_summary['transaction_date'].dt.strftime('%d-%b'), rotation=45)
ax1.grid(True)

lines_1, labels_1 = ax1.get_legend_handles_labels()
lines_2, labels_2 = ax2.get_legend_handles_labels()
ax1.legend(lines_1 + lines_2, labels_1 + labels_2, loc='upper left')

plt.tight_layout()
plt.show()


# In[40]:


correlation = daily_summary['total_transactions'].corr(daily_summary['failure_rate_%'])
print(f"Correlation between total transactions and failure rate: {correlation:.3f}")


# In[41]:


correlation = hourly_summary['total_transactions'].corr(daily_summary['failure_rate_%'])
print(f"Correlation between total transactions and failure rate: {correlation:.3f}")


# In[42]:


df['revenue'] = df['charge_amount'] + df['collection_charge_amount']


# In[43]:


total_revenue = df['revenue'].sum()


# In[44]:


print("march total revenue:", total_revenue)


# In[45]:


total_b2c_revenue = df['charge_amount'].sum()
total_c2b_revenue = df['collection_charge_amount'].sum()


# In[46]:


print("total b2c revenue:", total_b2c_revenue)
print("total c2b revenue:", total_c2b_revenue)


# In[47]:


df['transaction_type'].value_counts()


# In[48]:


type_analysis = df.groupby('transaction_type').agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x == 'FAILED').sum())
)

type_analysis['failure_rate_%'] = (
    type_analysis['failed_transactions'] /
    type_analysis['total_transactions'] * 100
)

type_analysis = type_analysis.reset_index()

type_analysis


# In[49]:


filtered_df = df[df['transaction_status'].isin(['UNDER REVIEW', 'PROCESSING'])]


# In[50]:


filtered_df.to_excel('March_transactions_underreview_processing.xlsx', index=False)


# In[51]:


net_success_df = df[
    (df['transaction_status'] == 'SUCCESS') &
    (df['reversal_status'] != 'NOT REVERSED')
]

total_net_success = len(net_success_df)

print(f"Total Net Successful Transactions: {total_net_success}")

total_transactions = len(df)
net_success_rate = (total_net_success / total_transactions) * 100
print(f"Net Success Rate: {net_success_rate:.2f}%")


# In[52]:


kpi_summary = pd.DataFrame({
    'Metric': [
        'Total Transactions',
        'Success Count',
        'Failed Count',
        'Reversed Count',
        'Success Rate (%)',
        'Failed Rate (%)',
        'Reversal Rate (%)'
    ],
    'Value': [
        total_txn,
        success_count,
        failed_count,
        reversed_count,
        round(success_rate, 2),
        round(failed_rate, 2),
        round(reversal_rate, 2)
    ]
})


# In[53]:


with pd.ExcelWriter('full_transaction_report.xlsx', engine='xlsxwriter') as writer:

    daily_summary.to_excel(writer, sheet_name='Daily Summary', index=False)

    hourly_summary.to_excel(writer, sheet_name='Hourly Summary', index=False)

    kpi_summary.to_excel(writer, sheet_name='KPI Summary', index=False)

    channel_analysis.to_excel(writer, sheet_name='Channel Analysis', index=False)

    type_analysis.to_excel(writer, sheet_name='Type Analysis', index=False)

print("Full report exported successfully.")


# In[54]:


hourly_summary = df.groupby([df['initiation_time'].dt.date, 'hour']).agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.str.upper() == 'FAILED').sum())
).reset_index()

hourly_summary['failure_rate_%'] = (hourly_summary['failed_transactions'] / hourly_summary['total_transactions']) * 100

hourly_summary.rename(columns={'transaction_date': 'date'}, inplace=True)

hourly_summary.head(10)


# In[55]:


hourly_summary.to_excel('hourly summary.xlsx', index=False)


# In[56]:


hourly_summary.tail()


# In[57]:


df['initiation_time'] = pd.to_datetime(df['initiation_time'], errors='coerce')
df['hour'] = df['initiation_time'].dt.hour


# In[58]:


hourly_summary = df.groupby([df['initiation_time'].dt.date, 'hour', 'to_channel']).agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.str.upper() == 'FAILED').sum())
).reset_index()


# In[59]:


hourly_summary['failure_rate_%'] = (
    hourly_summary['failed_transactions'] / hourly_summary['total_transactions'] * 100
)

hourly_summary.rename(columns={'transaction_date': 'date', 'from_channel': 'channel'}, inplace=True)

hourly_summary.head(10)


# In[60]:


total_transactions_original = len(df)
print(f"Total transactions in original data: {total_transactions_original}")


# In[61]:


total_transactions_grouped = hourly_summary['total_transactions'].sum()
print(f"Sum of total_transactions in hourly_summary: {total_transactions_grouped}")


# In[62]:


df['initiation_time'] = pd.to_datetime(df['initiation_time'], errors='coerce')

df['to_channel'] = df['to_channel'].fillna('SasaPay_Jazia')

df['hour'] = df['initiation_time'].dt.hour.fillna(-1).astype(int)

hourly_summary = df.groupby([df['initiation_time'].dt.date, 'hour', 'to_channel'], dropna=False).agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.fillna('').astype(str).str.upper() == 'FAILED').sum())
).reset_index()

hourly_summary.rename(columns={'initiation_time': 'date', 'to_channel': 'channel'}, inplace=True)

hourly_summary['failure_rate_%'] = (
    hourly_summary['failed_transactions'] / hourly_summary['total_transactions'] * 100
)

print("Total transactions (raw):", len(df))
print("Total transactions in hourly_summary:", hourly_summary['total_transactions'].sum())
print("Total failed transactions in hourly_summary:", hourly_summary['failed_transactions'].sum())


# In[63]:


hourly_summary.to_excel('channels_failure_rate.xlsx', index=False)


# In[64]:


unique_channels = df['to_channel'].unique()
print("Unique channels in the data:")
print(unique_channels)

missing_channels_count = df['to_channel'].isna().sum()
print(f"\nNumber of rows with missing to_channel: {missing_channels_count}")


# In[65]:


unknown_channels = df[df['to_channel'].str.upper() == 'UNKNOWN']

check_columns = ['transaction_date', 'initiation_time', 'account_number', 'transaction_status', 'to_channel', 'from_channel', 'transaction_reference']
print(f"Total UNKNOWN to_channel transactions: {len(unknown_channels)}\n")

print(unknown_channels[check_columns].head(20))

unknown_channels[check_columns].to_csv('unknown_channel_transactions.csv', index=False)
print("\n✅ Exported UNKNOWN channel transactions to 'unknown_channel_transactions.csv'")


# In[ ]:





# In[ ]:




