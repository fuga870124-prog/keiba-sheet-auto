# 一覧シート更新
# ==========================================

if summary_rows:

    run_with_retry(
        summary_ws.update,
        values=summary_rows,
        range_name="A2"
    )

run_with_retry(
    summary_ws.freeze,
    rows=1
)


# ==========================================
# 最終結果
# ==========================================

print("\n")
print("================================")
print("全レース取得終了")
print("================================")

print("開催日:", race_date)
print("対象レース:", len(race_list))
print("成功:", success_count)
print("失敗:", failure_count)
print("出走馬数:", total_horses)

print("ファイル名:", file_name)
print("スプレッドシートURL:")
print(spreadsheet.url)

if failed_races:

    print("\n失敗レース一覧")

    for item in failed_races:

        print(
            item["course"],
            item["race_no"],
            "R",
            item["error"]
        )

print("================================")

# 失敗があればログ上でも異常終了にする
if failure_count > 0:
    raise RuntimeError(
        f"{failure_count}レースの取得に失敗しました。"
        "ログを確認してください。"
    )
