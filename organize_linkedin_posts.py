#!/usr/bin/env python3
"""
LinkedIn Posts Organizer
- Downloads all Apify datasets
- Creates organized folder structure per author on Desktop
- Creates consolidated .xlsx with 3 sheets:
  1. All Posts
  2. Posts with 10k+ likes
  3. Posts with 50k+ likes
"""

import json, csv, os, re, sys, subprocess
from datetime import datetime

ILLEGAL_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]')
def sanitize(value):
    """Remove illegal XML characters that openpyxl rejects."""
    if isinstance(value, str):
        return ILLEGAL_CHARS_RE.sub('', value)
    return value


try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not found. Run: pip install openpyxl")
    sys.exit(1)

TOKEN = os.environ.get("APIFY_API_TOKEN", "")
BASE_DIR = os.path.expanduser("~/Desktop/LinkedIn posts scraped")
EXCEL_FILE = os.path.join(BASE_DIR, "LinkedIn_Posts_Consolidated.xlsx")

# All dataset IDs
DATASETS = {
    "batch0_search": "1VgWSBIphZs9BRe5r",
    "batch1_profiles": "cx5FB5hXsdpWqShDq",
    "batch2_profiles": "eWbUSqocxsebQW64d",
    "batch3_profiles": "3sY9clEbjrDSI2OWX",
    "batch4_profiles": "x7FjhUeYfqkbJrKf7",
    "batch5_profiles": "b2iHlvO4wz6AiMFBf",
    "batch6_profiles": "wRq2dcBCLYLBomNQe",
    "batch7_profiles": "7aD3Z5CtvTvrb6O7q",
    "batch8_profiles": "fToPfThD2oVbMKoDG",
}


CACHE_DIR = os.path.expanduser("~/Downloads/linkedin_cache")

def fetch_dataset(dataset_id, name):
    os.makedirs(CACHE_DIR, exist_ok=True)
    cache_file = os.path.join(CACHE_DIR, f"{name}.json")
    if os.path.exists(cache_file):
        print(f"  📦 {name} (cached)...", end=" ", flush=True)
        try:
            with open(cache_file, "r", encoding="utf-8") as f:
                data = json.load(f)
            print(f"✅ {len(data)} items")
            return data
        except Exception as e:
            print(f"⚠️ Cache read failed, downloading... {e}")

    if not TOKEN:
        print(f"❌ Error: APIFY_API_TOKEN environment variable is not set. Cannot download live dataset {name}.")
        return []

    url = f"https://api.apify.com/v2/datasets/{dataset_id}/items?token={TOKEN}&format=json&clean=true"
    print(f"  📥 {name}...", end=" ", flush=True)
    try:
        result = subprocess.run(
            ["curl", "-s", url],
            capture_output=True, text=True, timeout=180
        )
        if result.returncode != 0:
            print(f"❌ curl error: {result.stderr[:100]}")
            return []
        data = json.loads(result.stdout)
        print(f"✅ {len(data)} items")
        try:
            with open(cache_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False)
        except Exception as e:
            print(f"⚠️ Cache save failed: {e}")
        return data
    except Exception as e:
        print(f"❌ {e}")
        return []



COLUMNS = [
    "author_name", "author_profile_url", "author_profile_id", "author_headline",
    "author_type", "author_avatar",
    "post_url", "post_urn", "post_type",
    "content",
    "likes", "comments_count", "shares",
    "image_urls", "image_count", "video_url",
    "article_title", "article_url", "article_subtitle",
    "posted_date", "posted_timestamp", "posted_ago",
    "is_repost", "original_author", "original_url", "original_content",
    "share_audience", "input_url", "source_batch",
]




def normalize_post(post, source):
    if "error" in post:
        return None

    row = {}
    row["source_batch"] = source
    row["post_url"] = post.get("url") or post.get("linkedinUrl") or ""
    row["post_urn"] = post.get("urn") or post.get("id") or ""
    row["post_type"] = post.get("type") or ""
    row["content"] = (post.get("text") or post.get("content") or "").strip()

    # Author
    author = post.get("author", {})
    if isinstance(author, dict):
        row["author_name"] = author.get("name") or post.get("authorName") or ""
        row["author_profile_url"] = author.get("linkedinUrl") or post.get("authorProfileUrl") or ""
        row["author_profile_id"] = author.get("publicIdentifier") or post.get("authorProfileId") or ""
        row["author_headline"] = author.get("info") or author.get("occupation") or ""
        row["author_type"] = author.get("type") or post.get("authorType") or ""
        avatar = author.get("avatar", {})
        row["author_avatar"] = (avatar.get("url", "") if isinstance(avatar, dict) else "") or post.get("authorProfilePicture", "")
    else:
        row["author_name"] = post.get("authorName") or ""
        row["author_profile_url"] = post.get("authorProfileUrl") or ""
        row["author_profile_id"] = post.get("authorProfileId") or ""
        row["author_headline"] = ""
        row["author_type"] = post.get("authorType") or ""
        row["author_avatar"] = post.get("authorProfilePicture") or ""

    # Engagement
    engagement = post.get("engagement")
    if isinstance(engagement, dict) and engagement:
        row["likes"] = int(engagement.get("likes", 0) or 0)
        row["comments_count"] = int(engagement.get("comments", 0) or 0)
        row["shares"] = int(engagement.get("shares", 0) or 0)
    else:
        row["likes"] = int(post.get("numLikes", 0) or 0)
        row["comments_count"] = int(post.get("numComments", 0) or 0)
        row["shares"] = int(post.get("numShares", 0) or 0)


    # Reaction breakdown
    reactions = []
    if isinstance(engagement, dict):
        reactions = engagement.get("reactions", [])
    if not reactions:
        reactions = post.get("reactions", [])
    if isinstance(reactions, list):
        for r in reactions:
            if isinstance(r, dict) and "type" in r and "count" in r:
                row[f"reaction_{r['type'].lower()}"] = r.get("count", 0)

    # Images
    images = post.get("images") or post.get("postImages") or []
    if isinstance(images, list):
        img_urls = []
        for img in images:
            if isinstance(img, str):
                img_urls.append(img)
            elif isinstance(img, dict):
                img_urls.append(img.get("url", ""))
        row["image_urls"] = " | ".join(filter(None, img_urls))
        row["image_count"] = len(img_urls)
    else:
        row["image_urls"] = ""
        row["image_count"] = 0

    # Video
    video = post.get("linkedinVideo") or post.get("postVideo") or ""
    if isinstance(video, dict):
        row["video_url"] = video.get("url", "") or video.get("source", "")
    elif isinstance(video, str):
        row["video_url"] = video
    else:
        row["video_url"] = ""

    # Article
    article = post.get("article", {})
    if isinstance(article, dict):
        row["article_title"] = article.get("title", "")
        row["article_url"] = article.get("url", "") or article.get("link", "")
        row["article_subtitle"] = article.get("subtitle", "")
    else:
        row["article_title"] = ""
        row["article_url"] = ""
        row["article_subtitle"] = ""

    # Timestamps
    posted_at = post.get("postedAt", {})
    if isinstance(posted_at, dict):
        row["posted_date"] = posted_at.get("date", "")
        row["posted_timestamp"] = posted_at.get("timestamp", "")
        row["posted_ago"] = posted_at.get("postedAgoText", "") or posted_at.get("postedAgoShort", "")
    else:
        row["posted_date"] = post.get("postedAtISO", "")
        row["posted_timestamp"] = post.get("postedAtTimestamp", "")
        row["posted_ago"] = post.get("timeSincePosted", "")

    # Misc
    row["share_audience"] = post.get("shareAudience", "")
    row["input_url"] = post.get("inputUrl", "")

    # Repost
    root_share = post.get("rootShare", {})
    if isinstance(root_share, dict) and root_share:
        row["is_repost"] = True
        row["original_author"] = root_share.get("authorName", "")
        row["original_url"] = root_share.get("url", "")
        row["original_content"] = (root_share.get("text", "") or "").strip()[:500]
    else:
        row["is_repost"] = False
        row["original_author"] = ""
        row["original_url"] = ""
        row["original_content"] = ""

    return row


def safe_folder_name(name):
    """Create a filesystem-safe folder name."""
    if not name:
        return "Unknown Author"
    name = re.sub(r'[<>:"/\\|?*]', '', name)
    name = name.strip('. ')
    return name or "Unknown Author"


def create_folder_structure(posts_by_author):
    """Create folders per author with individual post files."""
    print(f"\n📁 Creating folder structure at: {BASE_DIR}")
    os.makedirs(BASE_DIR, exist_ok=True)

    for author_name, posts in posts_by_author.items():
        folder_name = safe_folder_name(author_name)
        author_dir = os.path.join(BASE_DIR, folder_name)
        os.makedirs(author_dir, exist_ok=True)

        # Sort posts by likes descending
        posts.sort(key=lambda x: x.get("likes", 0), reverse=True)

        # Write author summary
        summary_path = os.path.join(author_dir, "_PROFILE_SUMMARY.txt")
        with open(summary_path, "w", encoding="utf-8") as f:
            f.write(f"{'='*60}\n")
            f.write(f"AUTHOR: {author_name}\n")
            f.write(f"{'='*60}\n\n")
            if posts:
                f.write(f"Profile URL:  {posts[0].get('author_profile_url', 'N/A')}\n")
                f.write(f"Profile ID:   {posts[0].get('author_profile_id', 'N/A')}\n")
                f.write(f"Headline:     {posts[0].get('author_headline', 'N/A')}\n")
                f.write(f"Avatar:       {posts[0].get('author_avatar', 'N/A')}\n\n")
            f.write(f"Total Posts:  {len(posts)}\n")
            total_likes = sum(p.get("likes", 0) for p in posts)
            f.write(f"Total Likes:  {total_likes:,}\n")
            avg_likes = total_likes // len(posts) if posts else 0
            f.write(f"Avg Likes:    {avg_likes:,}\n")
            top_likes = max(p.get("likes", 0) for p in posts) if posts else 0
            f.write(f"Max Likes:    {top_likes:,}\n")
            posts_10k = sum(1 for p in posts if p.get("likes", 0) >= 10000)
            f.write(f"Posts 10k+:   {posts_10k}\n\n")
            f.write(f"{'='*60}\n")
            f.write(f"TOP 10 POSTS BY LIKES\n")
            f.write(f"{'='*60}\n\n")
            for i, p in enumerate(posts[:10]):
                f.write(f"#{i+1} | {p.get('likes',0):,} likes | {p.get('comments_count',0):,} comments | {p.get('shares',0):,} shares\n")
                f.write(f"URL: {p.get('post_url','')}\n")
                f.write(f"Date: {p.get('posted_date','') or p.get('posted_ago','')}\n")
                content_preview = (p.get("content", "") or "")[:200]
                f.write(f"Content: {content_preview}...\n\n")

        # Write individual post files
        for i, post in enumerate(posts):
            likes = post.get("likes", 0)
            post_num = f"{i+1:04d}"
            filename = f"post_{post_num}_{likes}likes.json"
            post_path = os.path.join(author_dir, filename)
            with open(post_path, "w", encoding="utf-8") as f:
                json.dump(post, f, indent=2, default=str, ensure_ascii=False)

        # Also write a CSV per author
        author_csv = os.path.join(author_dir, f"_ALL_POSTS.csv")
        with open(author_csv, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=COLUMNS, extrasaction="ignore")
            writer.writeheader()
            for p in posts:
                # Flatten content for CSV
                row = dict(p)
                row["content"] = (row.get("content", "") or "").replace("\n", " ")[:2000]
                writer.writerow(row)

        # AI Summary data file - top posts for AI analysis
        ai_data = {
            "author_name": author_name,
            "author_profile_url": posts[0].get("author_profile_url", "") if posts else "",
            "author_headline": posts[0].get("author_headline", "") if posts else "",
            "total_posts": len(posts),
            "total_likes": sum(p.get("likes", 0) for p in posts),
            "avg_likes": sum(p.get("likes", 0) for p in posts) // len(posts) if posts else 0,
            "max_likes": max(p.get("likes", 0) for p in posts) if posts else 0,
            "posts_10k_plus": sum(1 for p in posts if p.get("likes", 0) >= 10000),
            "posts_5k_plus": sum(1 for p in posts if p.get("likes", 0) >= 5000),
            "post_types": {},
            "top_30_posts": [],
            "all_content_snippets": [],
        }
        for p in posts:
            pt = p.get("post_type", "unknown")
            ai_data["post_types"][pt] = ai_data["post_types"].get(pt, 0) + 1
        for p in posts[:30]:
            ai_data["top_30_posts"].append({
                "likes": p.get("likes", 0),
                "comments": p.get("comments_count", 0),
                "shares": p.get("shares", 0),
                "content": (p.get("content", "") or "")[:1000],
                "post_type": p.get("post_type", ""),
                "has_image": bool(p.get("image_urls")),
                "has_video": bool(p.get("video_url")),
                "posted_date": p.get("posted_date", ""),
            })
        # Sample of all posts for topic analysis
        for p in posts:
            content = (p.get("content", "") or "").strip()
            if content:
                ai_data["all_content_snippets"].append(content[:300])

        ai_data_path = os.path.join(author_dir, "_AI_SUMMARY_DATA.json")
        with open(ai_data_path, "w", encoding="utf-8") as f:
            json.dump(ai_data, f, indent=2, default=str, ensure_ascii=False)

    print(f"  ✅ Created {len(posts_by_author)} author folders")


def write_excel(all_posts):
    """Write consolidated Excel with 3 sheets."""
    print(f"\n📊 Creating Excel file...")

    wb = Workbook()

    # Styles
    header_font = Font(name="Inter", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="1B1C1D", end_color="1B1C1D", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_align = Alignment(vertical="top", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin", color="D2D3D6"),
        right=Side(style="thin", color="D2D3D6"),
        top=Side(style="thin", color="D2D3D6"),
        bottom=Side(style="thin", color="D2D3D6"),
    )
    viral_fill = PatternFill(start_color="E4F5E5", end_color="E4F5E5", fill_type="solid")
    mega_fill = PatternFill(start_color="ECF1FF", end_color="ECF1FF", fill_type="solid")

    sheets_config = [
        ("All Posts", all_posts),
        ("10k+ Likes", [p for p in all_posts if p.get("likes", 0) >= 10000]),
        ("50k+ Likes", [p for p in all_posts if p.get("likes", 0) >= 50000]),
    ]

    excel_columns = [
        ("Author Name", "author_name", 25),
        ("Author Profile URL", "author_profile_url", 35),
        ("Author Headline", "author_headline", 35),
        ("Post URL", "post_url", 40),
        ("Post Type", "post_type", 12),
        ("Content", "content", 60),
        ("Likes", "likes", 12),
        ("Comments", "comments_count", 12),
        ("Shares", "shares", 12),
        ("Image URLs", "image_urls", 40),
        ("Image Count", "image_count", 10),
        ("Video URL", "video_url", 40),
        ("Article Title", "article_title", 30),
        ("Article URL", "article_url", 35),
        ("Posted Date", "posted_date", 22),
        ("Posted Ago", "posted_ago", 15),
        ("Is Repost", "is_repost", 10),
        ("Original Author", "original_author", 20),
        ("Author Profile ID", "author_profile_id", 20),
        ("Author Avatar", "author_avatar", 40),
        ("Post URN", "post_urn", 30),
    ]

    for sheet_idx, (sheet_name, sheet_data) in enumerate(sheets_config):
        if sheet_idx == 0:
            ws = wb.active
            ws.title = sheet_name
        else:
            ws = wb.create_sheet(title=sheet_name)

        # Headers
        for col_idx, (header, key, width) in enumerate(excel_columns, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        # Freeze top row
        ws.freeze_panes = "A2"

        # Auto-filter
        ws.auto_filter.ref = f"A1:{get_column_letter(len(excel_columns))}1"

        # Data rows
        for row_idx, post in enumerate(sheet_data, 2):
            likes = post.get("likes", 0)
            for col_idx, (header, key, width) in enumerate(excel_columns, 1):
                value = post.get(key, "")
                # Truncate long content for Excel
                if key == "content" and isinstance(value, str):
                    value = value.replace("\n", " ")[:5000]
                if key == "is_repost":
                    value = "Yes" if value else "No"
                
                cell = ws.cell(row=row_idx, column=col_idx, value=sanitize(value))
                cell.alignment = cell_align
                cell.border = thin_border

                # Highlight viral posts
                if likes >= 50000:
                    cell.fill = mega_fill
                elif likes >= 10000:
                    cell.fill = viral_fill

            # Cap rows at 100k to avoid memory issues
            if row_idx > 100001:
                break

        print(f"  ✅ Sheet '{sheet_name}': {len(sheet_data)} rows")

    # Save
    wb.save(EXCEL_FILE)
    file_size = os.path.getsize(EXCEL_FILE) / (1024 * 1024)
    print(f"  💾 Saved: {EXCEL_FILE} ({file_size:.1f} MB)")


def main():
    print("=" * 60)
    print("🔗 LinkedIn Posts Organizer")
    print(f"📅 {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    # 1. Download all datasets
    print("\n📥 DOWNLOADING DATASETS...")
    all_raw = []
    for name, dataset_id in DATASETS.items():
        items = fetch_dataset(dataset_id, name)
        for item in items:
            normalized = normalize_post(item, name)
            if normalized:
                all_raw.append(normalized)

    print(f"\n  Total valid posts: {len(all_raw)}")

    # 2. Deduplicate
    seen = set()
    all_posts = []
    for p in all_raw:
        key = p.get("post_urn") or p.get("post_url") or (p.get("content", "") or "")[:100]
        if key and key not in seen:
            seen.add(key)
            all_posts.append(p)

    print(f"  After dedup: {len(all_posts)}")

    # Sort by likes
    all_posts.sort(key=lambda x: x.get("likes", 0), reverse=True)

    # 3. Group by author
    posts_by_author = {}
    for p in all_posts:
        name = p.get("author_name") or "Unknown"
        if name not in posts_by_author:
            posts_by_author[name] = []
        posts_by_author[name].append(p)

    # 4. Stats
    print(f"\n{'='*60}")
    print("📊 STATS")
    print(f"{'='*60}")
    print(f"  Unique posts:      {len(all_posts):,}")
    print(f"  Unique authors:    {len(posts_by_author)}")
    likes_list = [p.get("likes", 0) for p in all_posts]
    print(f"  Posts 50k+ likes:  {sum(1 for l in likes_list if l >= 50000)}")
    print(f"  Posts 10k+ likes:  {sum(1 for l in likes_list if l >= 10000)}")
    print(f"  Posts 5k+ likes:   {sum(1 for l in likes_list if l >= 5000)}")
    print(f"  Posts 1k+ likes:   {sum(1 for l in likes_list if l >= 1000)}")
    print(f"\n  🏆 TOP 20 POSTS:")
    for i, p in enumerate(all_posts[:20]):
        print(f"    #{i+1:2d} | {p.get('likes',0):>8,} likes | {p.get('author_name',''):25s} | {(p.get('content','') or '')[:50]}...")

    print(f"\n  👤 AUTHORS BY POST COUNT:")
    sorted_authors = sorted(posts_by_author.items(), key=lambda x: len(x[1]), reverse=True)
    for name, posts in sorted_authors[:30]:
        top = max(p.get("likes", 0) for p in posts)
        total = sum(p.get("likes", 0) for p in posts)
        print(f"    {name:30s} | {len(posts):4d} posts | top: {top:>8,} | total: {total:>10,} likes")

    # 5. Create folder structure
    create_folder_structure(posts_by_author)

    # 6. Create Excel
    write_excel(all_posts)

    # 7. Summary file
    summary_path = os.path.join(BASE_DIR, "_SUMMARY.txt")
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write(f"LinkedIn Posts Scraped - Summary\n")
        f.write(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"{'='*60}\n\n")
        f.write(f"Total Unique Posts: {len(all_posts):,}\n")
        f.write(f"Total Authors:      {len(posts_by_author)}\n")
        f.write(f"Posts 50k+ likes:   {sum(1 for l in likes_list if l >= 50000)}\n")
        f.write(f"Posts 10k+ likes:   {sum(1 for l in likes_list if l >= 10000)}\n")
        f.write(f"Posts 5k+ likes:    {sum(1 for l in likes_list if l >= 5000)}\n")
        f.write(f"Posts 1k+ likes:    {sum(1 for l in likes_list if l >= 1000)}\n\n")
        f.write(f"Folder Structure:\n")
        f.write(f"  ~/Desktop/LinkedIn posts scraped/\n")
        f.write(f"    ├── LinkedIn_Posts_Consolidated.xlsx\n")
        f.write(f"    ├── _SUMMARY.txt\n")
        for name, posts in sorted_authors:
            f.write(f"    ├── {safe_folder_name(name)}/ ({len(posts)} posts)\n")

    print(f"\n{'='*60}")
    print(f"✅ DONE!")
    print(f"📁 Output: ~/Desktop/LinkedIn posts scraped/")
    print(f"📊 Excel:  LinkedIn_Posts_Consolidated.xlsx")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
