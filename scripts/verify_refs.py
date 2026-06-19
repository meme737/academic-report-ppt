#!/usr/bin/env python3
"""
CrossRef 文献验证工具
用法: python verify_refs.py <查询词文件> [--output result.json]

输入文件每行一个查询词（中英文均可），脚本会：
1. 搜索 CrossRef API
2. 验证 DOI 可解析性（doi.org 302 跳转）
3. 输出 JSON 格式验证结果，包含作者、标题、期刊、年份、DOI、卷期页码

示例 queries.txt:
---
人工湿地 污水处理 脱氮除磷
constructed wetland nitrogen removal
河道生态修复 技术对比
---
"""

import requests, json, sys, time, urllib.parse
from pathlib import Path

CROSSREF_BASE = "https://api.crossref.org/works"
DOI_RESOLVER = "https://doi.org"
HEADERS = {
    'User-Agent': 'AcademicReportBot/1.0 (mailto:student@example.com)'
}

def search_crossref(query, rows=5):
    """搜索 CrossRef 返回候选文献列表"""
    params = {
        'query.title': query,
        'rows': rows,
        'sort': 'relevance'
    }
    url = f"{CROSSREF_BASE}?{urllib.parse.urlencode(params)}"
    r = requests.get(url, headers=HEADERS, timeout=15)
    r.raise_for_status()
    data = r.json()

    results = []
    for item in data.get('message', {}).get('items', []):
        # 提取作者
        authors = []
        for a in item.get('author', [])[:5]:
            family = a.get('family', '')
            given = a.get('given', '')
            authors.append(f"{family} {given}".strip())

        # 提取年份
        issued = item.get('issued', {}).get('date-parts', [[None]])[0]
        year = issued[0] if issued else None

        # 提取期刊名
        container = item.get('container-title', [''])[0] if item.get('container-title') else ''

        results.append({
            'title': item.get('title', [''])[0],
            'authors': authors,
            'journal': container,
            'year': year,
            'doi': item.get('DOI'),
            'type': item.get('type'),
            'volume': item.get('volume'),
            'issue': item.get('issue'),
            'page': item.get('page'),
        })
    return results


def verify_doi(doi):
    """验证 DOI 是否可解析（返回有效 URL 或 None）"""
    if not doi:
        return None
    try:
        r = requests.head(f"{DOI_RESOLVER}/{doi}",
                         headers=HEADERS,
                         timeout=10,
                         allow_redirects=True)
        if r.status_code in (200, 302, 301):
            return r.url
        return None
    except Exception:
        return None


def format_citation(r, index=None):
    """格式化为参考文献条目"""
    prefix = f"[{index}] " if index else ""
    authors = ", ".join(r['authors'][:3])
    if len(r['authors']) > 3:
        authors += " 等"

    parts = [prefix, authors + ". ", r['title'], " [J]. "]
    if r['journal']:
        parts.append(r['journal'] + ", ")
    if r['year']:
        parts.append(str(r['year']) + ", ")
    if r['volume']:
        parts.append(r['volume'])
        if r['issue']:
            parts.append(f"({r['issue']})")
        parts.append(": ")
    if r['page']:
        parts.append(r['page'] + ".")

    return "".join(parts)


def main():
    import argparse
    parser = argparse.ArgumentParser(description='CrossRef 文献验证工具')
    parser.add_argument('input', help='查询词文件（每行一个查询）')
    parser.add_argument('--output', '-o', default='verified_refs.json', help='输出 JSON 文件')
    parser.add_argument('--rows', '-r', type=int, default=5, help='每个查询返回条数')
    parser.add_argument('--min-refs', type=int, default=6, help='最少需要文献数')
    parser.add_argument('--min-english', type=int, default=2, help='最少英文文献数')
    args = parser.parse_args()

    # 读取查询
    queries = []
    with open(args.input, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith('#'):
                queries.append(line)

    print(f"🔍 共 {len(queries)} 个查询词，每个最多返回 {args.rows} 条...")

    all_results = []
    seen_dois = set()

    for query in queries:
        print(f"\n📚 搜索: {query}")
        results = search_crossref(query, args.rows)

        for r in results:
            doi = r.get('doi')
            if not doi or doi in seen_dois:
                continue
            seen_dois.add(doi)

            # 验证 DOI
            print(f"   ✓ 验证: {doi} ... ", end='', flush=True)
            resolved = verify_doi(doi)
            if resolved:
                print("✅ 有效")
                r['verified'] = True
                r['resolved_url'] = resolved
            else:
                print("❌ 无效")
                r['verified'] = False

            all_results.append(r)
            time.sleep(0.3)  # 尊重 API 速率限制

    # 分类统计
    verified = [r for r in all_results if r.get('verified')]
    english = [r for r in verified if not any('一' <= c <= '鿿' for c in (r.get('title') or ''))]
    journal_papers = [r for r in verified if r.get('type') in ('journal-article', 'proceedings-article')]

    print(f"\n{'='*60}")
    print(f"📊 统计：总计 {len(all_results)} | 有效 {len(verified)} | "
          f"期刊 {len(journal_papers)} | 英文 {len(english)}")

    # 达标检查
    checks = []
    if len(verified) >= args.min_refs:
        checks.append(f"✅ 总数 ≥ {args.min_refs}")
    else:
        checks.append(f"❌ 总数 {len(verified)} < {args.min_refs}（缺 {args.min_refs - len(verified)} 篇）")

    if len(journal_papers) >= 4:
        checks.append(f"✅ 期刊论文 ≥ 4")
    else:
        checks.append(f"❌ 期刊论文 {len(journal_papers)} < 4")

    if len(english) >= args.min_english:
        checks.append(f"✅ 英文文献 ≥ {args.min_english}")
    else:
        checks.append(f"❌ 英文文献 {len(english)} < {args.min_english}")

    for c in checks:
        print(c)

    # 输出格式化的参考文献列表
    print(f"\n📝 参考文献列表（已验证的 TOP {args.min_refs}）：")
    for i, r in enumerate(verified[:args.min_refs], 1):
        print(format_citation(r, i))
        if r.get('doi'):
            print(f"   DOI: https://doi.org/{r['doi']}")

    # 保存 JSON
    with open(args.output, 'w', encoding='utf-8') as f:
        json.dump({
            'stats': {
                'total': len(all_results),
                'verified': len(verified),
                'journal_papers': len(journal_papers),
                'english': len(english),
            },
            'verified': verified,
            'all': all_results,
        }, f, ensure_ascii=False, indent=2)

    print(f"\n💾 完整结果已保存至 {args.output}")


if __name__ == '__main__':
    main()
