#!/usr/bin/env python3
"""
両学長リベ大 朝ライブ 自動起動スクリプト
ライブ配信が始まったら自動でブラウザを開きます。

使い方:
  1. YouTube Data API v3 キーを取得してください
     https://console.cloud.google.com/
  2. 環境変数に設定するか、引数で渡す:
     export YOUTUBE_API_KEY="YOUR_API_KEY"
     python3 watch_ryo_live.py

  または:
     python3 watch_ryo_live.py --api-key YOUR_API_KEY

オプション:
  --interval  チェック間隔（秒）デフォルト: 60
  --hours     監視する時間帯 例: "6-10" (6時〜10時) デフォルト: 5-12
"""

import argparse
import os
import sys
import time
import webbrowser
from datetime import datetime

try:
    import urllib.request
    import urllib.parse
    import json
except ImportError:
    print("Python標準ライブラリが見つかりません。Python 3.x が必要です。")
    sys.exit(1)

# 両学長リベラルアーツ大学 チャンネルID
CHANNEL_ID = "UCz3K1XkSSoFD60mKyOF7jaA"
CHANNEL_NAME = "両学長リベラルアーツ大学"
YOUTUBE_API_BASE = "https://www.googleapis.com/youtube/v3/search"


def check_live_stream(api_key: str) -> dict | None:
    """
    YouTube APIでチャンネルのライブ配信を確認する。
    ライブ中なら動画情報を返し、配信していなければ None を返す。
    """
    params = {
        "part": "snippet",
        "channelId": CHANNEL_ID,
        "eventType": "live",
        "type": "video",
        "key": api_key,
    }
    url = YOUTUBE_API_BASE + "?" + urllib.parse.urlencode(params)

    try:
        with urllib.request.urlopen(url, timeout=10) as response:
            data = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        error_body = e.read().decode("utf-8")
        try:
            error_json = json.loads(error_body)
            message = error_json.get("error", {}).get("message", str(e))
        except Exception:
            message = str(e)
        print(f"[エラー] YouTube API: {message}")
        return None
    except Exception as e:
        print(f"[エラー] リクエスト失敗: {e}")
        return None

    items = data.get("items", [])
    if not items:
        return None

    # 最初のライブ動画を返す
    item = items[0]
    video_id = item["id"]["videoId"]
    title = item["snippet"]["title"]
    return {
        "video_id": video_id,
        "title": title,
        "url": f"https://www.youtube.com/watch?v={video_id}",
    }


def is_within_watch_hours(hours_range: str) -> bool:
    """指定した時間帯かどうかを判定する（例: "5-12"）"""
    try:
        start_h, end_h = map(int, hours_range.split("-"))
        current_h = datetime.now().hour
        return start_h <= current_h < end_h
    except ValueError:
        return True  # パース失敗時は常にチェック


def main():
    parser = argparse.ArgumentParser(
        description="両学長リベ大の朝ライブを検知して自動でブラウザを開く"
    )
    parser.add_argument(
        "--api-key",
        default=os.environ.get("YOUTUBE_API_KEY", ""),
        help="YouTube Data API v3 キー (環境変数 YOUTUBE_API_KEY でも設定可)",
    )
    parser.add_argument(
        "--interval",
        type=int,
        default=60,
        help="チェック間隔（秒）デフォルト: 60",
    )
    parser.add_argument(
        "--hours",
        default="5-12",
        help='監視する時間帯 例: "5-12"（5時〜12時）デフォルト: 5-12',
    )
    parser.add_argument(
        "--no-hours-limit",
        action="store_true",
        help="時間帯制限を無効にして常時監視",
    )
    args = parser.parse_args()

    if not args.api_key:
        print("=" * 60)
        print("YouTube Data API キーが設定されていません。")
        print()
        print("取得方法:")
        print("  1. https://console.cloud.google.com/ にアクセス")
        print("  2. プロジェクトを作成し YouTube Data API v3 を有効化")
        print("  3. 認証情報 > APIキーを作成")
        print()
        print("設定方法 (いずれか):")
        print("  export YOUTUBE_API_KEY='YOUR_API_KEY'")
        print("  python3 watch_ryo_live.py --api-key YOUR_API_KEY")
        print("=" * 60)
        sys.exit(1)

    print("=" * 60)
    print(f"  {CHANNEL_NAME} ライブ配信 監視スクリプト")
    print("=" * 60)
    if args.no_hours_limit:
        print(f"  監視時間帯: 常時")
    else:
        print(f"  監視時間帯: {args.hours} 時")
    print(f"  チェック間隔: {args.interval} 秒")
    print("  停止: Ctrl+C")
    print("=" * 60)

    opened_videos: set[str] = set()

    try:
        while True:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            if args.no_hours_limit or is_within_watch_hours(args.hours):
                print(f"[{now}] ライブ配信を確認中...", end=" ", flush=True)
                live = check_live_stream(args.api_key)

                if live and live["video_id"] not in opened_videos:
                    print(f"\n[ライブ配信開始!] {live['title']}")
                    print(f"  URL: {live['url']}")
                    print("  ブラウザを開きます...")
                    webbrowser.open(live["url"])
                    opened_videos.add(live["video_id"])
                elif live:
                    print(f"配信中 (開封済み): {live['title']}")
                else:
                    print("配信なし")
            else:
                current_h = datetime.now().hour
                start_h = int(args.hours.split("-")[0])
                print(f"[{now}] 監視時間外 ({current_h}時) - {start_h}時まで待機中...")

            time.sleep(args.interval)

    except KeyboardInterrupt:
        print("\n\n監視を停止しました。")


if __name__ == "__main__":
    main()
