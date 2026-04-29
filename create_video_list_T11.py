# 首先检查并安装必要的第三方库（仅首次需要）
import subprocess
import sys

def ensure_packages():
    """自动安装所需第三方库（若未安装）"""
    packages = {
        "pytz":   "pytz",
        "isodate": "isodate",
    }
    for module_name, pip_name in packages.items():
        try:
            __import__(module_name)
        except ImportError:
            print(f"⚠️  正在安装{pip_name}库...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pip_name])
            print(f"✅ {pip_name}库安装完成")

# 执行依赖检查/安装
ensure_packages()

# 导入核心库
import pandas as pd
import os
import re
import time
from datetime import datetime
import pytz  # 时区转换核心库
from openpyxl.styles import Font, Border, Side
from openpyxl import load_workbook
from googleapiclient.discovery import build
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from isodate import parse_duration

# -------------------------- YouTube API 核心配置项 --------------------------
SCOPES = ["https://www.googleapis.com/auth/youtube.readonly"]
CLIENT_SECRET_PATH = "client_secret_videotitle.json"  # 你的秘钥文件
TOKEN_PATH = "token.json"                             # 授权自动生成，无需修改
API_SERVICE_NAME = "youtube"
API_VERSION = "v3"
REQUEST_DELAY = 1                                     # 批次间延时，防API配额超限
BATCH_SIZE = 50                                       # 单批次最大50个（API官方限制）

# -------------------------- 业务核心配置项 --------------------------
# 源文件路径（反写直接覆盖）
main_excel = "分组视频列表 新+旧 FINAL.xlsx"  # 主文件，最终反写直接覆盖
match_excel = "分组与片单匹配表.xlsx"          # 匹配表（仅用于新表分组补全加入分组）
# 文件夹配置（三个核心文件夹都要生成「！不加分组」TXT）
folder1 = "1evel_Asian_group_ID"               # 1evel Asian专属分组文件夹
folder2 = "YB_Media_group_ID"                  # YB Media专属分组文件夹
folder3 = "运营导出分组_List"                   # 片单三级分类运营文件夹
# 需保留的片单列表
KEEP_PLAYLISTS = {
    "山海", "点众", "天桥", "未来梦", "友和", "欢瑞世纪", "奇树有鱼", "稻谷",
    "青榕", "骑士", "猫眼视界", "百川", "纯然映画", "九海", "星仪", "盛仓",
    "掌玩", "七彩世界", "泽林", "中文在线", "亿点点"
}
# 有效CMS列表
VALID_CMS = ["1evel Asian", "YB Media"]
# 临时/报错文件
temp_file = "补充查询.xlsx"  # 存放需要补全的视频ID
deleted_video_file = "视频已删除.txt"  # 无法查询到时长的视频ID报错文件
ungroup_report_file = "不加分组频道异常报告.txt"  # 频道分组检查异常报告
# 分组关键词配置
UNGROUP_KEYWORD = "！不加分组"  # 不加分组（仅folder1/folder2使用，已不再生成TXT）
IGNORE_KEYWORD  = "！已删除"    # 已删除（全部忽略，不生成TXT）
YOUDEL_KEYWORD  = "！又删除"    # 又删除（仅输出到folder1/folder2，不输出到folder3）
# 昆仑视频配置
KL_FOLDER       = "昆仑"
KL_PLAYLIST     = "昆仑万维"    # 来自片单列的筛选值
KL_VIDEO_FILE   = "昆仑视频分频道.xlsx"  # 输出文件名
# 不加分组频道ID文件（由create_channel_list_T3生成）
UNGROUP_CHANNEL_FILE = "不加分组频道ID.txt"

# -------------------------- 工具函数：通用功能 --------------------------
def safe_filename(name):
    """替换Windows/Linux非法文件/文件夹字符"""
    illegal_chars = ["/", "\\", ":", "*", "?", "\"", "<", ">", "|"]
    for char in illegal_chars:
        name = name.replace(char, "_")
    return name if name and str(name).strip() else "未知分组"

def create_folder(path):
    """创建文件夹，已存在则不报错（打印创建日志）"""
    os.makedirs(path, exist_ok=True)
    print(f"📂 文件夹创建/已存在：{path}")
    return path

def parse_duration_to_seconds(duration_str):
    """将ISO 8601时长转换为总秒数，失败返回-1，无时长返回0"""
    if pd.isna(duration_str) or not duration_str or str(duration_str).strip() in ["无时长", "", "None"]:
        return 0
    try:
        duration = parse_duration(str(duration_str))
        return int(duration.total_seconds())
    except Exception:
        return -1

# 核心函数：UTC转北京时间
def format_date_to_beijing_time(date_str):
    """
    将API返回的UTC时间（2026-02-03T12:30:45Z）转为北京时间（UTC+8）
    输出格式：YYYY-MM-DD HH:MM:SS
    空值/无效值返回空字符串（留空以便下次运行继续补充查询）
    """
    # 第一步：优先处理所有空值类型（解决NA布尔值模糊问题）
    if pd.isna(date_str):  # 先判断是否为NA/NaN，避免布尔值模糊
        return ""
    # 第二步：处理空字符串/无效字符串
    if not date_str or str(date_str).strip() in ["无发布时间", "", "None"]:
        return ""
    
    raw_str = str(date_str).strip()
    # 处理API返回的ISO格式（2026-02-03T12:30:45Z）
    if "T" in raw_str and ("Z" in raw_str or "+" in raw_str):
        try:
            # 1. 解析ISO格式的UTC时间
            if "Z" in raw_str:
                # 替换Z为UTC时区标识
                dt_utc = datetime.fromisoformat(raw_str.replace("Z", "+00:00"))
            else:
                dt_utc = datetime.fromisoformat(raw_str)
            
            # 2. 定义北京时间时区（UTC+8）
            tz_beijing = pytz.timezone("Asia/Shanghai")
            # 3. 将UTC时间转为北京时间
            dt_beijing = dt_utc.astimezone(tz_beijing)
            
            # 4. 格式化输出（含完整日期+时间）
            return dt_beijing.strftime("%Y-%m-%d %H:%M:%S")
        except Exception as e:
            print(f"⚠️  时间解析失败（{raw_str}）：{e}，返回原始值")
            return raw_str
    # 处理已有日期时间格式（非API返回）
    elif " " in raw_str and len(raw_str) >= 19:
        # 已是完整日期时间，直接返回
        return raw_str
    # 仅日期无时间的（兼容旧数据）
    elif len(raw_str) == 10 and "-" in raw_str:
        # 补充北京时间0点（仅兼容旧数据，API返回数据不会走到这里）
        return f"{raw_str} 00:00:00"
    # 其他格式直接返回
    else:
        return raw_str

def is_ungroup_keyword(text):
    """判断文本是否为「！不加分组」"""
    if pd.isna(text) or not text:
        return False
    return str(text).strip() == UNGROUP_KEYWORD

def is_youdel_keyword(text):
    """判断文本是否为「！又删除」"""
    if pd.isna(text) or not text:
        return False
    return str(text).strip() == YOUDEL_KEYWORD

# 新增函数：生成「！不加分组」TXT到指定文件夹
def generate_ungroup_txt(target_folder, cms_name, video_ids, group_keyword):
    """
    生成「！不加分组」TXT文件到指定文件夹
    :param target_folder: 目标文件夹路径
    :param cms_name: CMS名称（1evel Asian/YB Media）
    :param video_ids: 视频ID列表
    :param group_keyword: 分组关键词（！不加分组）
    """
    if not video_ids:
        print(f"⚠️  {target_folder}/{cms_name} 无有效视频ID，跳过{group_keyword} TXT生成")
        return
    
    # 生成安全的文件名
    safe_group = safe_filename(group_keyword)
    # 拼接TXT路径（folder1/folder2直接生成，folder3按原有逻辑）
    if "运营导出分组_List" in target_folder:
        # folder3保留原有子文件夹结构
        txt_path = os.path.join(target_folder, cms_name, f"{safe_group}.txt")
    else:
        # folder1/folder2直接在根目录生成
        txt_path = os.path.join(target_folder, f"{safe_group}.txt")
    
    # 写入TXT（确保编码为utf-8）
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(video_ids))
    print(f"✅ 成功生成：{txt_path} | 写入{len(video_ids)}个视频ID")

# 调整Excel样式，支持北京时间格式
def format_excel_style(file_path):
    """设置Excel样式：等线字体、无框线、视频ID文本格式、北京时间格式"""
    if not os.path.exists(file_path):
        return
    wb = load_workbook(file_path)
    normal_font = Font(name="等线", size=10)
    no_border = Border(
        left=Side(style=None), right=Side(style=None),
        top=Side(style=None), bottom=Side(style=None),
        outline=Side(style=None)
    )
    for ws in wb.worksheets:
        # 强制视频ID列为文本格式
        col_names = [cell.value for cell in ws[1]]  # 获取第一行标题
        if "视频ID" in col_names:
            vid_col_idx = col_names.index("视频ID") + 1  # 列索引从1开始
            for cell in ws[vid_col_idx]:
                cell.number_format = "@"  # 文本格式
                cell.font = normal_font
                cell.border = no_border
        # 上线日期列为北京时间格式（YYYY-MM-DD HH:MM:SS）
        if "上线日期" in col_names:
            date_col_idx = col_names.index("上线日期") + 1
            for cell in ws[date_col_idx]:
                if cell.value and cell.value != "" and cell.value != "无发布时间":
                    # 设置Excel日期时间格式，兼容北京时间
                    cell.number_format = "yyyy-mm-dd hh:mm:ss"
                cell.font = normal_font
                cell.border = no_border
        # 其他列设置样式
        for row in ws.iter_rows():
            for cell in row:
                if cell.font.name != "等线":
                    cell.font = normal_font
                if cell.border != no_border:
                    cell.border = no_border
    wb.save(file_path)
    wb.close()
    print(f"✅ Excel样式设置完成：{file_path}（等线字体+无框线+视频ID文本+北京时间格式）")

def write_deleted_video_ids(vid_list):
    """将无法查询到时长的视频ID写入【视频已删除.txt】"""
    if not vid_list:
        print(f"⚠️  无无法查询时长的视频ID，不生成{deleted_video_file}")
        return
    with open(deleted_video_file, "w", encoding="utf-8") as f:
        f.write("\n".join(vid_list))
    print(f"✅ 报错文件生成：{deleted_video_file} | 共{len(vid_list)}个ID")

# -------------------------- YouTube API 核心函数 --------------------------
def init_youtube_client():
    """初始化YouTube API客户端"""
    creds = None
    if os.path.exists(TOKEN_PATH):
        try:
            creds = Credentials.from_authorized_user_file(TOKEN_PATH, SCOPES)
        except Exception as e:
            print(f"⚠️  加载token失败，重新授权：{e}")
            os.remove(TOKEN_PATH)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(CLIENT_SECRET_PATH, SCOPES)
            creds = flow.run_local_server(port=0)
        with open(TOKEN_PATH, "w", encoding="utf-8") as f:
            f.write(creds.to_json())
    return build(API_SERVICE_NAME, API_VERSION, credentials=creds)

def get_batch_video_info(youtube, vid_batch):
    """批量查询视频信息（保留完整的UTC发布时间）"""
    batch_result = {
        vid: {"duration": "无时长", "title": "无标题", "publish_date": "无发布时间", "status": "未查询"}
        for vid in vid_batch
    }
    try:
        response = youtube.videos().list(part="snippet,contentDetails", id=",".join(vid_batch)).execute()
        for item in response.get("items", []):
            vid = item["id"]
            snippet = item["snippet"]
            content_details = item.get("contentDetails", {})
            # 保留API返回的原始UTC发布时间（关键：不做任何截断）
            raw_publish_date = snippet.get("publishedAt", "无发布时间")
            batch_result[vid] = {
                "duration": content_details.get("duration", "无时长"),
                "title": snippet.get("title", "无标题"),
                "publish_date": raw_publish_date,  # 原始UTC时间，后续统一转北京时间
                "status": "查询成功"
            }
    except Exception as e:
        print(f"⚠️  批次查询异常：{str(e)[:80]}")
    for vid in batch_result:
        if batch_result[vid]["status"] == "未查询":
            batch_result[vid]["status"] = "video_id无效/无权限/已删除"
    return batch_result

def batch_query_video_details(video_ids):
    """批量查询入口：过滤空ID，返回结果+无法查询时长的ID列表"""
    # 仅过滤空ID，保留-开头ID，不去重（同sheet已提前去重）
    video_ids = [str(vid).strip() for vid in video_ids if not pd.isna(vid) and vid and str(vid).strip()]
    total_vid = len(video_ids)
    if total_vid == 0:
        print("⚠️  无有效视频ID需要查询")
        return {}, []
    try:
        youtube = init_youtube_client()
        print("✅ YouTube API客户端初始化成功！")
    except Exception as e:
        print(f"❌ API初始化失败：{e}")
        print("🔍 排查：1.VPN全局开启 2.client_secret文件正确 3.启用YouTube Data API v3")
        return {}, []
    vid_batches = [video_ids[i:i+BATCH_SIZE] for i in range(0, total_vid, BATCH_SIZE)]
    all_results = {}
    total_batches = len(vid_batches)
    for batch_idx, vid_batch in enumerate(vid_batches, 1):
        print(f"\n📦 处理第{batch_idx}/{total_batches}批，共{len(vid_batch)}个视频ID")
        batch_result = get_batch_video_info(youtube, vid_batch)
        all_results.update(batch_result)
        time.sleep(REQUEST_DELAY)
    success_count = sum(1 for res in all_results.values() if res["status"] == "查询成功")
    fail_count = total_vid - success_count
    deleted_vid_list = [vid for vid, res in all_results.items() if res["duration"] == "无时长"]
    print(f"\n📊 API查询统计：成功{success_count}个 | 失败{fail_count}个")
    if fail_count > 0:
        fail_ids = [vid for vid, res in all_results.items() if res["status"] != "查询成功"]
        print(f"❌ 失败ID示例：{fail_ids[:5]}{'...' if len(fail_ids)>5 else ''}")
    print(f"📋 无法查询时长的视频ID数量：{len(deleted_vid_list)}")
    return all_results, deleted_vid_list

def load_ungroup_channel_ids():
    """读取不加分组频道ID列表（由create_channel_list_T3生成）"""
    if not os.path.exists(UNGROUP_CHANNEL_FILE):
        print(f"⚠️  未找到{UNGROUP_CHANNEL_FILE}，跳过不加分组频道处理")
        return set()
    with open(UNGROUP_CHANNEL_FILE, 'r', encoding='utf-8') as f:
        ids = set(line.strip() for line in f if line.strip())
    print(f"✅ 读取不加分组频道ID：{len(ids)}个")
    return ids


# -------------------------- 生成分组文件夹+TXT文件 --------------------------
def generate_group_folders(df_combined):
    """
    生成分组文件夹+TXT：
    - folder1/folder2（CMS专属）：含「！不加分组」TXT + 「！又删除」TXT + #分组TXT
      不含「！已删除」
    - folder3（运营导出分组_List）：仅含#分组TXT
      不含「！又删除」「！不加分组」「！已删除」
    """
    print("\n" + "-"*50)
    print("📁 开始生成分组文件夹和TXT文件")
    create_folder(folder1)
    create_folder(folder2)
    create_folder(folder3)
    print(f"✅ 3个基础文件夹：{folder1} / {folder2} / {folder3}")

    # --- 构建辅助掩码 ---
    df_combined["加入分组_clean"] = df_combined["加入分组"].fillna("").astype(str).str.strip()
    mask_youdel  = df_combined["加入分组_clean"] == YOUDEL_KEYWORD
    mask_ungroup = df_combined["加入分组_clean"] == UNGROUP_KEYWORD
    mask_deleted = df_combined["加入分组_clean"] == IGNORE_KEYWORD
    mask_hash    = df_combined["加入分组"].fillna("").astype(str).str.startswith("#")

    df_youdel  = df_combined[mask_youdel].copy()
    df_ungroup = df_combined[mask_ungroup].copy()
    df_deleted = df_combined[mask_deleted].copy()

    print(f"\n🔍 分组数据筛选日志：")
    print(f"   - 总有效数据行数：{len(df_combined)}")
    print(f"   - 【{YOUDEL_KEYWORD}】：{len(df_youdel)} 行 → folder1/folder2 TXT")
    print(f"   - 【{UNGROUP_KEYWORD}】：{len(df_ungroup)} 行 → folder1/folder2 TXT")
    print(f"   - 【{IGNORE_KEYWORD}】：{len(df_deleted)} 行 → 已忽略，不生成TXT")

    # ─── 第一步：「！不加分组」TXT → folder1 / folder2 ───
    print(f"\n📌 第一步：生成【{UNGROUP_KEYWORD}】TXT → folder1/folder2")
    if len(df_ungroup) > 0:
        for cms, target_folder in [("1evel Asian", folder1), ("YB Media", folder2)]:
            cms_data  = df_ungroup[df_ungroup["CMS"] == cms]
            video_ids = [v.strip() for v in cms_data["视频ID"].dropna().astype(str).tolist() if v.strip()]
            if video_ids:
                safe_kw  = safe_filename(UNGROUP_KEYWORD)
                txt_path = os.path.join(target_folder, f"{safe_kw}.txt")
                with open(txt_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(video_ids))
                print(f"✅ {target_folder}/{safe_kw}.txt | {len(video_ids)} 个视频ID")
            else:
                print(f"⚠️  {target_folder}（{cms}）无{UNGROUP_KEYWORD}数据，跳过")
    else:
        print(f"⚠️  无【{UNGROUP_KEYWORD}】数据，跳过")

    # ─── 第二步：「！又删除」TXT → folder1 / folder2（不输出到folder3） ───
    print(f"\n📌 第二步：生成【{YOUDEL_KEYWORD}】TXT → folder1/folder2")
    if len(df_youdel) > 0:
        for cms, target_folder in [("1evel Asian", folder1), ("YB Media", folder2)]:
            cms_data  = df_youdel[df_youdel["CMS"] == cms]
            video_ids = [v.strip() for v in cms_data["视频ID"].dropna().astype(str).tolist() if v.strip()]
            if video_ids:
                safe_kw  = safe_filename(YOUDEL_KEYWORD)
                txt_path = os.path.join(target_folder, f"{safe_kw}.txt")
                with open(txt_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(video_ids))
                print(f"✅ {target_folder}/{safe_kw}.txt | {len(video_ids)} 个视频ID")
            else:
                print(f"⚠️  {target_folder}（{cms}）无{YOUDEL_KEYWORD}数据，跳过")
    else:
        print(f"⚠️  无【{YOUDEL_KEYWORD}】数据，跳过")

    # ─── 第三步：#开头分组 → folder1 / folder2（排除！又删除/！不加分组/！已删除） ───
    df_hash12 = df_combined[mask_hash & ~mask_youdel & ~mask_ungroup & ~mask_deleted].copy()
    if len(df_hash12) > 0:
        print(f"\n📌 第三步：#分组 → folder1/folder2（共{len(df_hash12)}条）")
        for cms, cms_data in df_hash12.groupby("CMS"):
            target_folder = folder1 if cms == "1evel Asian" else folder2
            for group_name, group_data in cms_data.groupby("加入分组"):
                video_ids = [v.strip() for v in group_data["视频ID"].dropna().astype(str).tolist() if v.strip()]
                if not video_ids:
                    continue
                safe_group = safe_filename(str(group_name).strip())
                txt_path   = os.path.join(target_folder, f"{safe_group}.txt")
                with open(txt_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(video_ids))
                print(f"✅ {cms} → {txt_path} | {len(video_ids)} 个视频ID")
    else:
        print("⚠️  无#开头分组数据，跳过")

    # ─── 第四步：运营导出分组 → folder3（排除！又删除/！不加分组/！已删除） ───
    print(f"\n📌 第四步：运营#分组 → folder3（排除{YOUDEL_KEYWORD}/{UNGROUP_KEYWORD}/{IGNORE_KEYWORD}）")
    mask_playlist = df_combined["来自片单"].fillna("").isin(KEEP_PLAYLISTS)
    df_playlist   = df_combined[mask_playlist & mask_hash & ~mask_youdel & ~mask_ungroup & ~mask_deleted].copy()
    if len(df_playlist) > 0:
        print(f"✅ 有效运营数据：{len(df_playlist)} 条")
        for playlist_name, pl_data in df_playlist.groupby("来自片单"):
            pl_folder = create_folder(os.path.join(folder3, safe_filename(str(playlist_name).strip())))
            for cms, cms_data in pl_data.groupby("CMS"):
                cms_folder = create_folder(os.path.join(pl_folder, safe_filename(str(cms).strip())))
                for group_name, group_data in cms_data.groupby("加入分组"):
                    video_ids = [v.strip() for v in group_data["视频ID"].dropna().astype(str).tolist() if v.strip()]
                    if not video_ids:
                        continue
                    safe_group = safe_filename(str(group_name).strip())
                    txt_path   = os.path.join(cms_folder, f"{safe_group}.txt")
                    with open(txt_path, "w", encoding="utf-8") as f:
                        f.write("\n".join(video_ids))
                    print(f"✅ 片单{playlist_name} → {txt_path} | {len(video_ids)} 个视频ID")
    else:
        print("⚠️  无有效运营数据，跳过运营导出子文件夹生成")

    # 清理临时列
    if "加入分组_clean" in df_combined.columns:
        df_combined.drop("加入分组_clean", axis=1, inplace=True)

    print("✅ 分组文件夹+TXT生成完成！")
    print("-"*50)

# -------------------------- 昆仑视频导出 --------------------------
def generate_kunlun_video_file(df_combined):
    """
    筛选来自片单=「昆仑万维」的视频，输出到「昆仑/昆仑视频分频道.xlsx」
    输出列：视频ID、频道ID、CMS、上线日期、视频名称、时长
    """
    print(f"\n{'='*50}")
    print(f"📌 开始生成昆仑视频分频道文件")

    os.makedirs(KL_FOLDER, exist_ok=True)

    # 筛选昆仑万维
    mask = df_combined["来自片单"].fillna("").astype(str).str.strip() == KL_PLAYLIST
    kl_df = df_combined[mask].copy()

    if kl_df.empty:
        print(f"⚠️  未找到来自片单为「{KL_PLAYLIST}」的视频，跳过")
        return

    # 确保所需列存在
    out_cols = ["视频ID", "频道ID", "CMS", "上线日期", "视频名称", "时长"]
    for col in out_cols:
        if col not in kl_df.columns:
            kl_df[col] = ""

    kl_out = kl_df[out_cols].copy()
    kl_out["视频ID"] = kl_out["视频ID"].astype(str).str.strip()
    kl_out = kl_out[kl_out["视频ID"] != ""].drop_duplicates(subset=["视频ID"], keep="first")
    kl_out = kl_out.reset_index(drop=True)

    out_path = os.path.join(KL_FOLDER, KL_VIDEO_FILE)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        kl_out.to_excel(writer, sheet_name="昆仑视频", index=False)
    format_excel_style(out_path)

    print(f"✅ 昆仑视频分频道文件生成：{out_path}（共{len(kl_out)}个视频）")
    print(f"   CMS分布：{kl_out['CMS'].value_counts().to_dict()}")


# -------------------------- 主程序 --------------------------
def main():
    print("===== 开始执行：分组视频列表处理程序 V4.4（频道检查仅近2月+未查到留空+异常报告） =====")
    # 步骤1：读取主文件和匹配表
    print("\n🔍 读取主文件和分组匹配表...")
    main_sheets = pd.read_excel(
        main_excel, 
        sheet_name=None, 
        keep_default_na=False,  # 禁用默认NA解析，减少模糊值
        engine="openpyxl",
        header=0
    )
    print(f"✅ 主文件加载Sheet：{list(main_sheets.keys())}")
    # 读取匹配表
    match_sheet2 = pd.read_excel(
        match_excel, 
        sheet_name="表2", 
        keep_default_na=False,
        engine="openpyxl",
        header=0
    )
    match_required = ["片单", "原", "YB"]
    if not all(col in match_sheet2.columns for col in match_required):
        raise ValueError(f"❌ 匹配表表2缺少列：{match_required}")
    match_dict = {}
    for _, row in match_sheet2.iterrows():
        key = row["片单"].strip() if row["片单"] else None
        if key:
            match_dict[key] = {"原": row["原"].strip(), "YB": row["YB"].strip()}
    print(f"✅ 匹配表加载完成，共{len(match_dict)}条匹配规则")

    # 步骤2：仅处理「新表分组」
    print("\n📌 仅处理【新表分组】：补全数据+去重同sheet+API查询...")
    if "新表分组" not in main_sheets:
        raise ValueError("❌ 主文件缺少「新表分组」Sheet，程序终止")
    new_sheet = main_sheets["新表分组"].copy()
    # 同sheet内视频ID去重
    if "视频ID" in new_sheet.columns:
        original_rows = len(new_sheet)
        new_sheet = new_sheet.drop_duplicates(subset=["视频ID"], keep="first")
        dedup_rows = original_rows - len(new_sheet)
        print(f"✅ 新表分组同sheet去重完成：原{original_rows}行 → 去重后{len(new_sheet)}行")
    # 补全必要列
    main_required = ["CMS", "加入分组", "视频ID", "视频名称", "来自片单", "原/翻", "时长", "上线日期"]
    for col in main_required:
        if col not in new_sheet.columns:
            new_sheet[col] = ""
            print(f"⚠️  新表分组缺少{col}列，已补空")
    # 补全加入分组空值（修复NA判断）
    empty_group_mask = (new_sheet["加入分组"] == "") | pd.isna(new_sheet["加入分组"])
    empty_count = empty_group_mask.sum()
    if empty_count > 0:
        fill_num = 0
        for idx in new_sheet[empty_group_mask].index:
            f_col = str(new_sheet.loc[idx, "来自片单"]).strip() if not pd.isna(new_sheet.loc[idx, "来自片单"]) else ""
            g_col = str(new_sheet.loc[idx, "原/翻"]).strip() if not pd.isna(new_sheet.loc[idx, "原/翻"]) else ""
            if f_col in match_dict:
                fill_val = match_dict[f_col]["YB"] if g_col == "YB译配" else match_dict[f_col]["原"]
                if fill_val and fill_val != "":
                    new_sheet.loc[idx, "加入分组"] = fill_val
                    fill_num += 1
        print(f"✅ 新表分组加入分组补全：原空{empty_count}条 → 填充{fill_num}条")
    else:
        print("✅ 新表分组无空的加入分组，无需补全")

    # API查询补全数据（修复NA判断）
    need_query_mask = (
        (new_sheet["时长"] == "") |
        (new_sheet["视频名称"] == "") | (new_sheet["视频名称"] == "无标题") |
        (new_sheet["上线日期"] == "") | (new_sheet["上线日期"] == "无发布时间") | pd.isna(new_sheet["上线日期"])
    )
    need_query_df = new_sheet[need_query_mask][["视频ID"]].dropna()
    need_query_ids = need_query_df["视频ID"].astype(str).tolist()
    need_query_ids = [vid.strip() for vid in need_query_ids if vid.strip()]
    deleted_vid_list = []
    if need_query_ids:
        need_query_df.to_excel(temp_file, index=False, engine="openpyxl")
        print(f"✅ 生成临时文件：{temp_file}（共{len(need_query_ids)}个待查询ID）")
        query_results, deleted_vid_list = batch_query_video_details(need_query_ids)
        # 反写查询结果
        update_total = 0
        for idx in new_sheet.index:
            vid = new_sheet.loc[idx, "视频ID"]
            if pd.isna(vid) or vid.strip() == "":
                continue
            vid_str = str(vid).strip()
            if vid_str not in query_results:
                continue
            res = query_results[vid_str]
            # 补全时长：转秒数后反写
            if (pd.isna(new_sheet.loc[idx, "时长"]) or new_sheet.loc[idx, "时长"] == "") and res["duration"] != "无时长":
                duration_sec = parse_duration_to_seconds(res["duration"])
                new_sheet.loc[idx, "时长"] = duration_sec
                update_total += 1
            # 补全视频名称
            if (pd.isna(new_sheet.loc[idx, "视频名称"]) or new_sheet.loc[idx, "视频名称"] == "") and res["title"] != "无标题":
                new_sheet.loc[idx, "视频名称"] = res["title"]
                update_total += 1
            # 核心修复：补全上线日期为北京时间（含完整日期+时间）
            if (pd.isna(new_sheet.loc[idx, "上线日期"]) or new_sheet.loc[idx, "上线日期"] == "") and res["publish_date"] != "无发布时间":
                # 转换为北京时间并格式化（已修复NA问题）
                new_sheet.loc[idx, "上线日期"] = format_date_to_beijing_time(res["publish_date"])
                update_total += 1
        print(f"✅ 新表分组数据补全：共更新{update_total}个字段值（上线日期为北京时间）")
    else:
        print("✅ 新表分组无需要查询的ID，跳过API查询")

    # 步骤3：更新主Sheet字典
    print("\n🔗 更新主Sheet数据：仅替换新表分组，其他sheet不变...")
    main_sheets["新表分组"] = new_sheet
    # 合并数据（所有sheet的上线日期统一转为北京时间）
    df_list = []
    for sheet_name, df in main_sheets.items():
        df["sheet来源"] = sheet_name
        # 对所有sheet的上线日期列统一转为北京时间（修复NA判断）
        if "上线日期" in df.columns:
            df["上线日期"] = df["上线日期"].apply(format_date_to_beijing_time)
        df_list.append(df)
    df_combined = pd.concat(df_list, ignore_index=True)
    df_combined = df_combined[df_combined["CMS"].isin(VALID_CMS)]
    print(f"✅ 数据合并完成，有效CMS数据总行数：{len(df_combined)}")

    # 步骤3b：不加分组频道检查（仅检查最近两个自然月，不直接修改数据，生成报告文件）
    ungroup_cids = load_ungroup_channel_ids()
    if ungroup_cids and "频道ID" in df_combined.columns:
        today = datetime.now()
        if today.month <= 1:
            cutoff_date = datetime(today.year - 1, 12, 1)
        else:
            cutoff_date = datetime(today.year, today.month - 1, 1)
        cutoff_str = cutoff_date.strftime("%Y-%m-%d")
        print(f"📅 不加分组频道检查范围：{cutoff_str} 起（最近两个自然月）")

        def _is_recent(date_str):
            if pd.isna(date_str) or not date_str or str(date_str).strip() in ["", "无发布时间"]:
                return True
            try:
                return str(date_str).strip()[:10] >= cutoff_str
            except Exception:
                return True

        channel_mask = df_combined["频道ID"].astype(str).str.strip().isin(ungroup_cids)
        recent_mask = df_combined["上线日期"].apply(_is_recent)
        already_ungroup = df_combined["加入分组"].fillna("").astype(str).str.strip() == UNGROUP_KEYWORD
        problem_mask = channel_mask & recent_mask & ~already_ungroup
        skipped_count = (channel_mask & ~recent_mask).sum()

        problem_df = df_combined[problem_mask]
        if len(problem_df) > 0:
            report_lines = [
                f"不加分组频道异常报告（检查范围：{cutoff_str} 起，最近两个自然月）",
                f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                f"发现 {len(problem_df)} 条视频的频道属于「不加分组」频道，但当前分组不是「{UNGROUP_KEYWORD}」：",
                "-" * 80,
            ]
            for _, row in problem_df.iterrows():
                vid = str(row.get("视频ID", "")).strip()
                cid = str(row.get("频道ID", "")).strip()
                group = str(row.get("加入分组", "")).strip()
                date = str(row.get("上线日期", "")).strip()
                sheet = str(row.get("sheet来源", "")).strip()
                report_lines.append(
                    f"视频ID: {vid} | 频道ID: {cid} | 当前分组: {group} | 上线日期: {date} | 来源: {sheet}"
                )
            report_lines.append("-" * 80)
            report_lines.append(f"请检查以上视频并手动修改分组为「{UNGROUP_KEYWORD}」或确认当前分组正确。")
            with open(ungroup_report_file, "w", encoding="utf-8") as f:
                f.write("\n".join(report_lines))
            print(f"⚠️  发现{len(problem_df)}条分组异常，已生成报告：{ungroup_report_file}")
        else:
            correct_count = (channel_mask & recent_mask & already_ungroup).sum()
            print(f"✅ 近期视频频道检查通过（{correct_count}条已正确标记为{UNGROUP_KEYWORD}）")
            if os.path.exists(ungroup_report_file):
                os.remove(ungroup_report_file)
        if skipped_count > 0:
            print(f"⏭️  跳过{skipped_count}条既往视频（{cutoff_str}之前发布），保持原分组不检查")

    # 步骤4：生成分组文件夹+TXT（三个文件夹都包含！不加分组）
    generate_group_folders(df_combined)

    # 步骤4b：生成昆仑视频分频道文件
    generate_kunlun_video_file(df_combined)

    # 步骤5：生成视频已删除.txt
    write_deleted_video_ids(deleted_vid_list)

    # 步骤6：反写覆盖源文件（确保所有上线日期为北京时间）
    print("\n💾 反写数据，覆盖源文件...")
    with pd.ExcelWriter(
        main_excel, 
        engine="openpyxl", 
        mode="w"
    ) as writer:
        for sheet_name, df in main_sheets.items():
            if "视频ID" in df.columns:
                df["视频ID"] = df["视频ID"].astype(str)
            # 最终校验：确保上线日期是北京时间格式（修复NA判断）
            if "上线日期" in df.columns:
                df["上线日期"] = df["上线日期"].apply(format_date_to_beijing_time)
            df.to_excel(
                writer, 
                sheet_name=sheet_name, 
                index=False,
                header=True
            )
    # 设置样式（适配北京时间格式）
    format_excel_style(main_excel)
    print(f"✅ 源文件覆盖完成：{main_excel}（上线日期为北京时间，格式：YYYY-MM-DD HH:MM:SS）")

    # 最终提示
    print("\n" + "="*60)
    print("🎉 所有功能执行完成！")
    print("1. ✅ folder1/folder2 生成「！不加分组」TXT + 「！又删除」TXT + #分组TXT")
    print("   不含「！已删除」")
    print("2. ✅ folder3 仅生成#片单分组TXT")
    print("   不含「！又删除」「！不加分组」「！已删除」")
    print("3. ✅ UTC时间完整转为北京时间，保留日期+时间")
    print("   未查询到的发布时间和视频标题留空，下次运行继续补充查询")
    print(f"4. ✅ 昆仑视频分频道文件 → {KL_FOLDER}/{KL_VIDEO_FILE}")
    print(f"5. ✅ 不加分组频道检查仅近2个自然月，异常输出到 {ungroup_report_file}")
    print("="*60)

# 程序入口
if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n❌ 程序执行出错：{e}")
        import traceback
        traceback.print_exc()
        os._exit(1)