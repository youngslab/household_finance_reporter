import pandas as pd
import argparse
import os
from openpyxl import load_workbook
from finance import filter_date

import pandas as pd

# 타입: [지출|이체|수입]
#  - 지출:
#  - 수입:
#  - 이체: 이체는 지출과 수입 둘 중에 아무것에도 속하지 않은 데이터로, 분류가 잘못 되지 않았는지 확인이 필요하다.


def get_type_income(df: pd.DataFrame):
    return df[df['타입'] == '수입']


def get_type_outcome(df: pd.DataFrame):
    return df[df['타입'] == '지출']


def get_type_etc(df: pd.DataFrame):
    return df[df['타입'] == '이체']

# 카드대금


def get_last_month_credit_card_payment(df: pd.DataFrame):
    # 지난 달 카드 대금으로 나간 정보 확인
    return df[df['대분류'] == "카드대금"]


# Utilities
def drop_unneccessary_columns(df: pd.DataFrame):
    return df.drop(columns=['화폐', '시간'])


def filter_date(df: pd.DataFrame, *, year=None, month=None):
    res = None
    # 날짜 filtering
    if year is not None:
        res = df[(df['날짜'].dt.year == year)]

    if month is not None:
        res = df[(df['날짜'].dt.month == month)]

    return res


def append_or_replace_sheet(excel_path, sheet_name, df):
    # Check if the file already exists
    if os.path.exists(excel_path):
        # Load the Excel file with openpyxl
        book = load_workbook(excel_path)
        # Check if the sheet already exists in the Excel file
        if sheet_name in book.sheetnames:
            # If the sheet exists, remove it
            print(f"remove sheet {sheet_name}")
            del book[sheet_name]
            book.save(excel_path)
        writer = pd.ExcelWriter(excel_path, engine='openpyxl', mode='a')
    else:
        # If the file does not exist, create a new writer
        print("create new exel file")
        writer = pd.ExcelWriter(excel_path, engine='openpyxl')

    # Add the DataFrame to a new sheet or overwrite the existing sheet
    print(f"write a sheet {sheet_name}")
    df.to_excel(writer, sheet_name=sheet_name, index=False)
    writer.close()


def main(input_file, output_file, year, month, allowance_val, tmoney_val):
    df = pd.read_excel(input_file, sheet_name='가계부 내역')

    filtered = filter_date(df, year=year, month=month)

    summary = filtered[filtered['타입'] != '이체'].copy()

    # Add transportation and allowance items
    transportation = {'타입': '지출', '대분류': '청구', '소분류': '교통', '금액': tmoney_val}
    allowance = {'타입': '지출', '대분류': '청구', '소분류': '용돈', '금액': allowance_val}

    summary = pd.concat([summary, pd.DataFrame(
        [allowance, transportation])], ignore_index=True)

    # Add sum rows
    private_sum = summary[summary['대분류'] == '개인']['금액'].sum()
    private_row = {'타입': '지출', '대분류': '개인', '소분류': '합계', '금액': private_sum}
    claim_sum = summary[summary['대분류'] == '청구']['금액'].sum()
    claim_row = {'타입': '지출', '대분류': '청구', '소분류': '합계', '금액': claim_sum}
    income_sum = summary[summary['타입'] == '수입']['금액'].sum()
    income_row = {'타입': '수입', '대분류': '합계', '소분류': '합계', '금액': income_sum}

    summary = pd.concat([summary, pd.DataFrame(
        [claim_row, private_row, income_row])], ignore_index=True)

    # To 주영
    to_jy = {'타입': '하', '대분류': '정리', '소분류': '주영에게',
             '금액': income_sum + claim_sum}
    summary = pd.concat([summary, pd.DataFrame([to_jy])], ignore_index=True)

    report = summary[summary['대분류'] != '개인']
    report = report.groupby(['타입', '대분류', '소분류'])[
        '금액'].agg('sum').reset_index()

    detail = summary[(summary['대분류'] == '청구') & (summary['소분류'] == '기타')]

    append_or_replace_sheet(output_file, f'{year}_{month}_report', report)
    append_or_replace_sheet(output_file, f'{year}_{month}_detail', detail)

    summary = summary.groupby(['타입', '대분류', '소분류'])[
        '금액'].agg('sum').reset_index()
    append_or_replace_sheet(output_file, f'{year}_{month}_summary', summary)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Process household finance data.")
    parser.add_argument("input_file", help="Input Excel file path.")
    parser.add_argument("output_file", help="Output Excel file path.")
    parser.add_argument("year", type=int, help="Year to filter by.")
    parser.add_argument("month", type=int, help="Month to filter by.")
    parser.add_argument("--allowance", type=int, default=-
                        100000, help="Allowance amount.")
    parser.add_argument("--tmoney", type=int, default=0,
                        help="Transportation money.")

    args = parser.parse_args()

    main(args.input_file, args.output_file, args.year,
         args.month, args.allowance, args.tmoney)
