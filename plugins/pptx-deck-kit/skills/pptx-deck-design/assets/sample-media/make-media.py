#!/usr/bin/env python3
"""sample-visual.js で使う実物の画像（架空の店の画面）を作る。中身はすべて架空。
使い方: python3 make-media.py   （Pillow と、日本語の書体が要る。既定は macOS のヒラギノ角ゴシック）
"""
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
FONTS = ["/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc", "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc"]
f = lambda s, b=False: ImageFont.truetype(FONTS[1 if b else 0], s)
INK, SOFT, LINE, BLUE, PALE = "#1A1F2B", "#5A6372", "#E1E4EA", "#2F6BFF", "#EEF3FF"


def phone(reply, name):
    """同じ注文に、AI が返した返信の画面（スマートフォン）。会話の所だけを、大きな文字で描く。"""
    im = Image.new("RGB", (720, 800), "#FFFFFF"); d = ImageDraw.Draw(im)
    d.rounded_rectangle([8, 8, 712, 792], 56, fill="#FFFFFF", outline="#20242C", width=12)
    d.rectangle([20, 70, 700, 160], fill="#F5F6F8"); d.text((56, 92), "こむぎ堂　予約", font=f(38, True), fill=INK)
    # お客さんの注文（右・薄い灰）
    d.rounded_rectangle([170, 200, 676, 370], 28, fill="#ECEEF2")
    d.text((205, 228), "土曜の10時に、", font=f(44), fill=INK); d.text((205, 292), "食パンを2つ", font=f(44), fill=INK)
    # AI の返信（左・薄い青）。行ごとに描く
    y = 410
    h = 66 * len(reply) + 60
    d.rounded_rectangle([44, y, 640, y + h], 28, fill=PALE)
    for i, line in enumerate(reply):
        d.text((78, y + 30 + i * 66), line, font=f(44), fill=INK)
    return im


def table():
    """予約表の画面（タブレット）。表紙に使う。"""
    im = Image.new("RGB", (1600, 1150), "#FFFFFF"); d = ImageDraw.Draw(im)
    d.rounded_rectangle([10, 10, 1590, 1140], 50, fill="#FFFFFF", outline="#20242C", width=14)
    d.rectangle([24, 24, 1576, 150], fill="#F5F6F8")
    d.text((80, 58), "予約表　2月13日（土）", font=f(54, True), fill=INK)
    rows = [("9:00", "クロワッサン", "4個", False), ("10:00", "食パン", "2つ", True), ("11:30", "バゲット", "1本", False),
            ("13:00", "カレーパン", "6個", False), ("15:00", "あんパン", "5個", False), ("16:30", "食パン", "1つ", False)]
    for i, (t, name, n, on) in enumerate(rows):
        y = 190 + i * 150
        if on:
            d.rectangle([24, y, 1576, y + 150], fill=PALE); d.rectangle([24, y, 1576, y + 150], outline=BLUE, width=6)
        else:
            d.line([60, y + 150, 1540, y + 150], fill=LINE, width=3)
        d.text((80, y + 45), t, font=f(54, on), fill=INK if on else SOFT)
        d.text((380, y + 45), name, font=f(54, on), fill=INK if on else SOFT)
        d.text((1320, y + 45), n, font=f(54, on), fill=INK if on else SOFT)
        d.text((1430, y + 52), "AI", font=f(40, True), fill=BLUE)
    return im


phone(["ご予約を承りました。", "2月13日（土）10時、", "食パン2つです。", "変更は前日まで。"], "AI-A").save(HERE / "reply-a.png", optimize=True)
phone(["承知しました！", "お待ちしております。"], "AI-B").save(HERE / "reply-b.png", optimize=True)
phone(["土曜の10時は混みます。", "11時はいかが", "ですか？"], "AI-C").save(HERE / "reply-c.png", optimize=True)
table().save(HERE / "yoyaku.png", optimize=True)
