#!/usr/bin/env python3
"""
Bing 图片搜索下载工具
用法: python fetch_bing_images.py <关键词文件> --out <输出目录> [--count 5]

输入文件每行一个搜索关键词，脚本会：
1. 抓取 Bing Images 搜索结果
2. 解码 HTML 实体（&quot; / &quot; 等）
3. 下载图片并自动检测文件类型（扩展名补全）
4. 按序号命名：01-关键词-1.jpg, 01-关键词-2.png ...

示例 queries.txt:
---
杭州城西污水处理厂 全景
曝气池 活性污泥 污水处理
生态浮岛 河道修复
---
"""

import requests, re, os, sys, time, subprocess, argparse
from pathlib import Path
from urllib.parse import quote

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
    'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
    'Referer': 'https://www.bing.com/',
}


def search_bing_images(query, count=5):
    """搜索 Bing Images 并返回图片 URL 列表"""
    url = f"https://www.bing.com/images/search?q={quote(query)}&first=1"
    print(f"   🔍 请求: {url[:80]}...")

    r = requests.get(url, headers=HEADERS, timeout=15)
    r.raise_for_status()
    html = r.text

    # ⚠️ 关键步骤：解码多种 HTML 实体编码
    # Bing 的 JSON 数据可能被多层转义
    html_decoded = (html
        .replace('\\u0026quot;', '"')
        .replace('&quot;', '"')
        .replace('\\"', '"')
        .replace('\\/', '/')
    )

    # 提取 murl（实际图片 URL）
    urls = re.findall(r'"murl":"(https?:[^"]+)"', html_decoded)

    if not urls:
        # 回退：尝试其他可能的字段
        urls = re.findall(r'"mediaurl":"(https?:[^"]+)"', html_decoded)

    print(f"   找到 {len(urls)} 张图片")
    return urls[:count]


def detect_and_rename(filepath):
    """检测文件类型并补全扩展名"""
    # 方法1: 用 file 命令（Git Bash / WSL）
    try:
        result = subprocess.run(['file', '-b', '--mime-type', filepath],
                              capture_output=True, text=True, timeout=5)
        mime = result.stdout.strip()
        if 'image/jpeg' in mime:
            return rename_with_ext(filepath, '.jpg')
        elif 'image/png' in mime:
            return rename_with_ext(filepath, '.png')
        elif 'image/gif' in mime:
            return rename_with_ext(filepath, '.gif')
        elif 'image/webp' in mime:
            return rename_with_ext(filepath, '.webp')
    except Exception:
        pass

    # 方法2: 读文件头魔数
    try:
        with open(filepath, 'rb') as f:
            header = f.read(12)
        if header[:3] == b'\xff\xd8\xff':
            return rename_with_ext(filepath, '.jpg')
        elif header[:8] == b'\x89PNG\r\n\x1a\n':
            return rename_with_ext(filepath, '.png')
        elif header[:6] in (b'GIF87a', b'GIF89a'):
            return rename_with_ext(filepath, '.gif')
        elif header[:4] == b'RIFF' and header[8:12] == b'WEBP':
            return rename_with_ext(filepath, '.webp')
    except Exception:
        pass

    return filepath  # 无法识别，保持原样


def rename_with_ext(filepath, ext):
    """重命名文件添加扩展名"""
    if filepath.endswith(ext):
        return filepath
    new_path = filepath + ext
    os.rename(filepath, new_path)
    return new_path


def download_images(query, urls, output_dir, prefix, max_count):
    """下载图片并返回成功列表"""
    downloaded = []
    for i, img_url in enumerate(urls[:max_count]):
        try:
            # 从 URL 提取文件名
            filename = img_url.split('/')[-1].split('?')[0][:50]
            if not filename or '.' not in filename:
                filename = f"image_{i}"

            filepath = os.path.join(output_dir, f"{prefix}-{i+1}_{filename}")

            print(f"   📥 [{i+1}/{min(len(urls), max_count)}] {img_url[:60]}...", end=' ')
            r = requests.get(img_url, headers=HEADERS, timeout=20)
            r.raise_for_status()

            with open(filepath, 'wb') as f:
                f.write(r.content)

            # 检测并补全扩展名
            final_path = detect_and_rename(filepath)
            size_kb = os.path.getsize(final_path) / 1024
            print(f"✅ {os.path.basename(final_path)} ({size_kb:.0f}KB)")
            downloaded.append(final_path)

            time.sleep(0.5 + (i * 0.1))  # 礼貌间隔

        except Exception as e:
            print(f"❌ {str(e)[:40]}")
            continue

    return downloaded


def main():
    parser = argparse.ArgumentParser(description='Bing 图片搜索下载工具')
    parser.add_argument('input', help='搜索关键词文件（每行一个）')
    parser.add_argument('--out', '-o', required=True, help='输出目录')
    parser.add_argument('--count', '-c', type=int, default=3, help='每个关键词下载几张（默认3）')
    args = parser.parse_args()

    # 读取关键词
    queries = []
    with open(args.input, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith('#'):
                queries.append(line)

    # 创建输出目录
    os.makedirs(args.out, exist_ok=True)

    print(f"🖼️  共 {len(queries)} 个关键词，每个最多 {args.count} 张 → {args.out}\n")

    total_downloaded = 0
    for idx, query in enumerate(queries, 1):
        prefix = f"{idx:02d}-{query[:15].replace(' ', '-').replace('/', '-')}"
        print(f"[{idx}/{len(queries)}] {query}")

        urls = search_bing_images(query, args.count * 2)  # 多搜几张备用
        downloaded = download_images(query, urls, args.out, prefix, args.count)
        total_downloaded += len(downloaded)
        print()

    print(f"✅ 完成！共下载 {total_downloaded} 张图片到 {args.out}")


if __name__ == '__main__':
    main()
