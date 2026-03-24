import os
import pandas as pd


INPUT_FILE = "data/sales_data.xlsx"
INPUT_SHEET = "売上データ"
OUTPUT_FILE = "output/sales_summary.xlsx"


def load_excel(file_path: str, sheet_name: str) -> pd.DataFrame:
    """Excelファイルを読み込む"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"ファイルが見つかりません: {file_path}")

    return pd.read_excel(file_path, sheet_name=sheet_name)


def validate_columns(df: pd.DataFrame, required_columns: list[str]) -> None:
    """必要な列がそろっているか確認する"""
    missing_columns = [col for col in required_columns if col not in df.columns]
    if missing_columns:
        raise ValueError(f"必要な列が不足しています: {missing_columns}")


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """データを整理する"""
    required_columns = ["日付", "会社名", "商品名", "単価", "数量"]
    validate_columns(df, required_columns)

    df = df[required_columns].copy()

    # 必須列の欠損を削除
    df = df.dropna(subset=["会社名", "商品名", "単価", "数量"])

    # 数値に変換
    df["単価"] = pd.to_numeric(df["単価"], errors="coerce")
    df["数量"] = pd.to_numeric(df["数量"], errors="coerce")

    # 数値変換できなかった行を削除
    df = df.dropna(subset=["単価", "数量"])

    # 売上金額列を追加
    df["売上金額"] = df["単価"] * df["数量"]

    return df


def create_company_summary(df: pd.DataFrame) -> pd.DataFrame:
    """会社別の集計表を作成する"""
    company_summary = (
        df.groupby("会社名")
        .agg(
            売上合計=("売上金額", "sum"),
            注文件数=("会社名", "count")
        )
        .reset_index()
        .sort_values("売上合計", ascending=False)
    )

    company_summary["売上合計"] = company_summary["売上合計"].astype(int)
    return company_summary


def create_product_summary(df: pd.DataFrame) -> pd.DataFrame:
    """商品別の集計表を作成する"""
    product_summary = (
        df.groupby("商品名")
        .agg(
            売上合計=("売上金額", "sum"),
            注文件数=("商品名", "count")
        )
        .reset_index()
        .sort_values("売上合計", ascending=False)
    )

    product_summary["売上合計"] = product_summary["売上合計"].astype(int)
    return product_summary


def save_to_excel(company_df: pd.DataFrame, product_df: pd.DataFrame, output_path: str) -> None:
    """集計結果をExcelファイルに保存する"""
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        company_df.to_excel(writer, sheet_name="会社別集計", index=False)
        product_df.to_excel(writer, sheet_name="商品別集計", index=False)


def main() -> None:
    try:
        df = load_excel(INPUT_FILE, INPUT_SHEET)
        cleaned_df = clean_data(df)

        company_summary = create_company_summary(cleaned_df)
        product_summary = create_product_summary(cleaned_df)

        save_to_excel(company_summary, product_summary, OUTPUT_FILE)

        print("集計が完了しました。")
        print(f"出力ファイル: {OUTPUT_FILE}")

    except Exception as e:
        print(f"エラーが発生しました: {e}")


if __name__ == "__main__":
    main()