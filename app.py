# TIKTOKBOT - PHIÊN BẢN TINH GỌN CHO HUGGING FACE (CHỈ AUTO GEN)
import nest_asyncio
nest_asyncio.apply()

import asyncio
import os
import random
import datetime
import pandas as pd
import pickle
import base64
import requests
import json
import subprocess
import functools
import telegram.error

# Google & Vertex AI Libraries
import google.generativeai as genai
import google.api_core.exceptions
import vertexai
from vertexai.preview.vision_models import ImageGenerationModel
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from google.auth.transport.requests import Request
from google_auth_oauthlib.flow import InstalledAppFlow
from google.oauth2.credentials import Credentials

# Telegram Bot Libraries
from telegram import Update, InlineKeyboardMarkup, InlineKeyboardButton
from telegram.ext import Application, CommandHandler, CallbackQueryHandler, ContextTypes

# Image & Font Processing
from PIL import ImageFont

# --- CẤU HÌNH ĐƯỜNG DẪN TƯƠNG ĐỐI (CHO HUGGING FACE) ---
# Thư mục gốc là nơi file app.py được chạy
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

EXCEL_FILE_PATH = os.path.join(BASE_DIR, "Input/Input.xlsx")
COMMON_IMAGE_PATH = os.path.join(BASE_DIR, "ImageCommon/")
IMAGE_SAVE_PATH = os.path.join(BASE_DIR, "Image/")
MP3_SAVE_PATH = os.path.join(BASE_DIR, "Sound/")
MP4_SAVE_PATH = os.path.join(BASE_DIR, "Video/")
TEMP_PATH = os.path.join(BASE_DIR, "Temp/")
FONT_FILE_PATH = os.path.join(BASE_DIR, "Font/UVNButLong2.TTF")
YTB_MP3_BG_PATH = os.path.join(BASE_DIR, "YTB/Sound/ytb.mp3")
YTB_ACCOUNT_PATH = os.path.join(BASE_DIR, "YTB/Account/")

# --- CẤU HÌNH GOOGLE CLOUD & VERTEX AI ---
PROJECT_ID = 'awesome-ridge-467516-t6'
LOCATION = 'us-central1'
MODALNAME = 'imagen-4.0-generate-preview-06-06'

# --- BIẾN TOÀN CỤC & TRẠNG THÁI ---
TELEGRAM_BOT_TOKEN = ""
GOOGLE_TTS_API_KEY = ""
GEMINI_API_KEYS_LIST = []

# Trạng thái hội thoại
(MAIN_MENU_STATE,
 AUTOGEN_CHOOSE_IMAGE_SOURCE_STATE,
 AUTOGEN_ASK_VIDEO_COUNT_STATE,
 AUTOGEN_ASK_YT_UPLOAD_CONFIRM_STATE,
 AUTOGEN_ASK_YT_ACCOUNT_COUNT_STATE) = range(5)


# --- KEYBOARDS ---
MAIN_MENU_KEYBOARD = InlineKeyboardMarkup([
    [InlineKeyboardButton("✨ Bắt đầu Auto Gen", callback_data="start_autogen")]
])

AUTOGEN_IMAGE_SOURCE_KEYBOARD = InlineKeyboardMarkup([
    [InlineKeyboardButton("🎨 Tự động tạo ảnh mới", callback_data="autogen_img_auto")],
    [InlineKeyboardButton("🖼️ Dùng ảnh có sẵn", callback_data="autogen_img_common")]
])

AUTOGEN_VIDEO_COUNT_KEYBOARD = InlineKeyboardMarkup([
    [InlineKeyboardButton(s, callback_data=f"autogen_count_{s}") for s in ["1", "2", "3", "5", "7"]],
    [InlineKeyboardButton(s, callback_data=f"autogen_count_{s}") for s in ["10", "15", "20", "25", "30"]]
])

AUTOGEN_YT_UPLOAD_CONFIRM_KEYBOARD = InlineKeyboardMarkup([
    [InlineKeyboardButton("✅ Có, tự động upload", callback_data="autogen_yt_yes")],
    [InlineKeyboardButton("❌ Không", callback_data="autogen_yt_no")]
])

AUTOGEN_YT_ACCOUNT_COUNT_KEYBOARD = InlineKeyboardMarkup([
    [InlineKeyboardButton(str(i), callback_data=f"autogen_yt_acc_{i}") for i in range(1, 6)],
    [InlineKeyboardButton(str(i), callback_data=f"autogen_yt_acc_{i}") for i in range(6, 11)]
])

# --- HÀM KHỞI TẠO VÀ CẤU HÌNH ---
async def setup_bot():
    """
    Khởi tạo bot, đọc API keys từ secrets và file Excel, tạo các thư mục cần thiết.
    """
    global TELEGRAM_BOT_TOKEN, GOOGLE_TTS_API_KEY, GEMINI_API_KEYS_LIST

    print("🚀 Bắt đầu quá trình khởi tạo bot...")

    # 1. Tạo các thư mục cần thiết
    for path in [IMAGE_SAVE_PATH, COMMON_IMAGE_PATH, MP3_SAVE_PATH, MP4_SAVE_PATH, TEMP_PATH, YTB_ACCOUNT_PATH,
                 os.path.join(BASE_DIR, "Input"), os.path.join(BASE_DIR, "Font"),
                 os.path.join(BASE_DIR, "YTB/Sound")]:
        os.makedirs(path, exist_ok=True)
    print("✅ Đã kiểm tra và tạo các thư mục.")

    # 2. Đọc secrets từ môi trường (Hugging Face Secrets)
    TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
    GOOGLE_TTS_API_KEY = os.getenv("GOOGLE_TTS_API_KEY")
    google_app_credentials_json = os.getenv("GOOGLE_APP_CREDENTIALS_JSON")

    if not all([TELEGRAM_BOT_TOKEN, GOOGLE_TTS_API_KEY, google_app_credentials_json]):
        print("❌ LỖI NGHIÊM TRỌNG: Vui lòng thiết lập TELEGRAM_BOT_TOKEN, GOOGLE_TTS_API_KEY, và GOOGLE_APP_CREDENTIALS_JSON trong Secrets của Hugging Face Space.")
        return False

    # 3. Ghi credentials JSON ra file tạm để Vertex AI sử dụng
    google_creds_path = os.path.join(BASE_DIR, "google_creds.json")
    with open(google_creds_path, "w") as f:
        f.write(google_app_credentials_json)
    os.environ['GOOGLE_APPLICATION_CREDENTIALS'] = google_creds_path
    print("✅ Đã cấu hình Google Application Credentials.")

    # 4. Đọc danh sách key Gemini từ file Excel
    try:
        df_input = pd.read_excel(EXCEL_FILE_PATH, sheet_name='Input', header=None)
        GEMINI_API_KEYS_LIST = df_input.iloc[1:, 0].dropna().astype(str).tolist()
        if not GEMINI_API_KEYS_LIST:
            print("❌ LỖI: Không tìm thấy key Gemini nào trong cột A, sheet 'Input' của file Excel.")
            return False
        print(f"✅ Đã đọc thành công {len(GEMINI_API_KEYS_LIST)} key Gemini từ Excel.")
    except FileNotFoundError:
        print(f"❌ LỖI: Không tìm thấy file Excel tại: {EXCEL_FILE_PATH}")
        return False
    except Exception as e:
        print(f"❌ LỖI không xác định khi đọc file Excel: {e}")
        return False

    # 5. Khởi tạo Vertex AI
    try:
        print("⏳ Đang khởi tạo Vertex AI...")
        vertexai.init(project=PROJECT_ID, location=LOCATION)
        print("✅ Khởi tạo Vertex AI thành công.")
    except Exception as e:
        print(f"❌ LỖI khi khởi tạo Vertex AI: {e}")
        return False

    print("🎉 Khởi tạo bot thành công!")
    return True

# --- CÁC HÀM TIỆN ÍCH (Excel, Gemini) ---
async def update_excel_cell(sheet_name: str, cell: str, value: str):
    """Hàm cập nhật một ô trong file Excel một cách an toàn."""
    try:
        # Sử dụng lock để tránh xung đột khi ghi file
        async with asyncio.Lock():
            try:
                with pd.ExcelFile(EXCEL_FILE_PATH, engine='openpyxl') as xls:
                    book = {sheet: pd.read_excel(xls, sheet_name=sheet, header=None) for sheet in xls.sheet_names}
            except FileNotFoundError:
                book = {}

            df = book.get(sheet_name, pd.DataFrame())
            col_idx = ord(cell[0].upper()) - ord('A')
            row_idx = int(cell[1:]) - 1

            # Mở rộng DataFrame nếu cần
            while row_idx >= len(df):
                df.loc[len(df)] = [None] * len(df.columns)
            while col_idx >= len(df.columns):
                df[len(df.columns)] = None

            df.iloc[row_idx, col_idx] = value
            book[sheet_name] = df

            with pd.ExcelWriter(EXCEL_FILE_PATH, engine='openpyxl') as writer:
                for s_name, s_data in book.items():
                    s_data.to_excel(writer, sheet_name=s_name, index=False, header=False)
    except Exception as e:
        print(f"❌ LỖI khi cập nhật Excel (ô {cell}, sheet '{sheet_name}'): {e}")

async def read_excel_cell(sheet_name: str, cell: str) -> str | None:
    """Đọc dữ liệu từ một ô cụ thể trong file Excel."""
    try:
        df = pd.read_excel(EXCEL_FILE_PATH, sheet_name=sheet_name, header=None, engine='openpyxl')
        col_idx = ord(cell[0].upper()) - ord('A')
        row_idx = int(cell[1:]) - 1

        if row_idx < df.shape[0] and col_idx < df.shape[1]:
            value = df.iloc[row_idx, col_idx]
            return None if pd.isna(value) else str(value).strip()
        return None
    except Exception as e:
        print(f"❌ LỖI khi đọc Excel (ô {cell}, sheet '{sheet_name}'): {e}")
        return None

async def generate_with_gemini_auto_retry(prompt: str):
    """Gọi Gemini và tự động đổi API key nếu gặp lỗi."""
    global GEMINI_API_KEYS_LIST
    start_index = random.randint(0, len(GEMINI_API_KEYS_LIST) - 1)
    current_index = start_index

    while True:
        try:
            current_key = GEMINI_API_KEYS_LIST[current_index]
            genai.configure(api_key=current_key)
            model = genai.GenerativeModel('models/gemini-1.5-flash')
            response = await model.generate_content_async(prompt)
            return response
        except (google.api_core.exceptions.PermissionDenied, google.api_core.exceptions.ResourceExhausted) as e:
            print(f"⚠️ Key Gemini index {current_index} bị lỗi. Đang chuyển key...")
            current_index = (current_index + 1) % len(GEMINI_API_KEYS_LIST)
            if current_index == start_index:
                raise Exception("Tất cả các API key của Gemini đều lỗi hoặc hết hạn mức.") from e
        except Exception as e:
            raise e

# --- CÁC HÀM XỬ LÝ LOGIC CỦA AUTO GEN ---
async def enhance_prompt(idea: str) -> str | None:
    """Sử dụng Gemini để biến ý tưởng thành prompt tạo ảnh chi tiết."""
    try:
        request = (
            "You are an expert AI prompt engineer. Your task is to convert a user's simple idea into a highly effective, structured image generation prompt using the 'Priming Structure Technique' to avoid anatomical and logical errors.\n\n"
            "**Priming Structure Technique Rules:**\n"
            "1.  **Identify the Master:** First, identify if the user's idea specifies 'Amitabha' or 'Shakyamuni'. The final prompt must focus on that single, specific identity.\n"
            "2.  **Include Chinese Specifier:** You MUST include the original Chinese style specifier, like (释迦牟尼佛风格), directly after the Master's name in the final output. This is a critical instruction for artistic style and must not be omitted.\n"
            "3.  **Anatomical Prime & Logical Pose (Start of Prompt):** ALWAYS begin the generated prompt with a simple anatomical statement **that includes a pose consistent with the user's idea.** \n"
            "    - If the idea describes a static action like meditating or sitting, use a sitting pose. Example: '...a serene man with (exactly two arms:1.5) ... sitting in a perfect lotus position.'\n"
            "    - If the idea describes a dynamic action like walking or standing, use a standing or walking pose. Example: '...a serene man with (exactly two arms:1.5) ... walking slowly and mindfully.'\n"
            "4.  **Layer Attributes:** After the priming statement, describe how 'this man' embodies the identified Buddhist Master. Add key iconographic features: a subtle ushnisha, elongated earlobed, and a soft radiant golden halo.\n"
            "5.  **Integrate Scene:** Weave the user's core idea (the scene, action, and atmosphere) into the prompt *after* the subject's physical and spiritual form has been fully described.\n"
            "6.  **Append Negative Prompt:** ALWAYS end the entire output with the provided negative prompt keywords. Do not add any headers like 'Negative Prompt:'.\n\n"
            "**CRITICAL Negative Prompt Keywords to append at the very end (Minimalist Version):**\n"
            "`negative prompt: (extra arms:2.0), (multiple arms:2.0), (multiple limbs:2.0), (mutated hands:1.5), bad anatomy, deformed, disfigured, blurry, low resolution`\n\n"
            f"**User's simple idea:** \"{idea}\"\n\n"
            "Now, generate one single, powerful prompt in English that strictly follows all the rules of the Priming Structure Technique:"
        )
        response = await generate_with_gemini_auto_retry(request)
        return response.text.strip().replace("\n", " ").replace("*", "")
    except Exception as e:
        print(f"❌ Lỗi khi tối ưu hóa prompt (enhance_prompt): {e}")
        return None

async def convert_text_to_mp3(text: str) -> str | None:
    """Chuyển văn bản thành file MP3 bằng Google TTS."""
    global GOOGLE_TTS_API_KEY
    ssml_text = f"<speak>{text}</speak>"
    url = f"https://texttospeech.googleapis.com/v1/text:synthesize?key={GOOGLE_TTS_API_KEY}"
    body = {
        "input": {"ssml": ssml_text},
        "voice": {"languageCode": "vi-VN", "name": "vi-VN-Wavenet-D", "ssmlGender": "MALE"},
        "audioConfig": {"audioEncoding": "MP3", "speakingRate": 0.9, "pitch": -2.0}
    }
    try:
        response = await asyncio.to_thread(requests.post, url, json=body)
        response.raise_for_status()
        audio_content = response.json().get("audioContent")
        if audio_content:
            audio_bytes = base64.b6decode(audio_content)
            full_path = os.path.join(MP3_SAVE_PATH, f"autogen_audio_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.mp3")
            with open(full_path, "wb") as f:
                f.write(audio_bytes)
            return full_path
        return None
    except Exception as e:
        print(f"❌ Lỗi khi gọi Google TTS API: {e}")
        return None

async def summarize_text_for_video(text: str, excel_row: int) -> list[str]:
    """Tóm tắt nội dung để làm phụ đề video."""
    try:
        request = (f"Tóm tắt nội dung sau thành 2 câu thật ngắn gọn và hấp dẫn để làm phụ đề video. Mỗi câu 6-10 từ. Chỉ trả về 2 câu này, mỗi câu trên một dòng.\n\nNội dung: \"{text}\"")
        response = await generate_with_gemini_auto_retry(request)
        lines = [line.strip().replace('"', '').replace(':', '') for line in response.text.strip().split('\n') if line.strip()]
        if len(lines) == 2:
            await update_excel_cell("AutoGen", f"D{excel_row}", lines[0])
            await update_excel_cell("AutoGen", f"E{excel_row}", lines[1])
            return lines
        return ["", ""]
    except Exception as e:
        print(f"❌ Lỗi khi tóm tắt nội dung cho hàng {excel_row}: {e}")
        return ["", ""]

def calculate_word_timestamps(text: str, mp3_duration: float) -> list[float]:
    """Ước tính thời điểm bắt đầu của mỗi từ để làm karaoke."""
    words = text.split()
    if not words: return []
    pause_time = (text.count('.') + text.count('?') + text.count('!')) * 0.5 + text.count(',') * 0.25
    net_speech_time = max(0, mp3_duration - pause_time)
    time_per_word = net_speech_time / len(words) if words else 0
    timestamps, current_time = [], 0.0
    for word in words:
        timestamps.append(current_time)
        current_time += time_per_word
        if word.endswith(('.', '?', '!')): current_time += 0.5
        elif word.endswith(','): current_time += 0.25
    return timestamps

async def generate_video(image_path: str, mp3_path: str, line1: str, line2: str, karaoke_text: str | None) -> str | None:
    """Tạo video hoàn chỉnh từ các thành phần đã có."""
    try:
        loop = asyncio.get_event_loop()
        ffprobe_cmd = ['ffprobe', '-v', 'error', '-show_entries', 'format=duration', '-of', 'default=noprint_wrappers=1:nokey=1', mp3_path]
        result = await loop.run_in_executor(None, functools.partial(subprocess.check_output, ffprobe_cmd, stderr=subprocess.PIPE))
        mp3_duration = float(result.decode('utf-8').strip())

        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"autogen_final_{timestamp}.mp4"
        full_output_path = os.path.join(MP4_SAVE_PATH, output_filename)
        escaped_font_path = FONT_FILE_PATH.replace('\\', '/')
        all_text_filters = []

        # Phụ đề cố định
        base_text_style = f"fontfile='{escaped_font_path}':fontcolor=yellow:fontsize=60:box=1:boxcolor=black@0.5:boxborderw=10"
        line_spacing = 80
        if line1 and not pd.isna(line1):
            for i, word in enumerate(str(line1).split()):
                escaped_word = word.replace("'", "'\\''")
                all_text_filters.append(f"drawtext=text='{escaped_word}':x=100:y={220 + i*line_spacing}:{base_text_style}")
        if line2 and not pd.isna(line2):
            for i, word in enumerate(str(line2).split()):
                escaped_word = word.replace("'", "'\\''")
                all_text_filters.append(f"drawtext=text='{escaped_word}':x=w-100-text_w:y={220 + i*line_spacing}:{base_text_style}")

        # Phụ đề karaoke động
        if karaoke_text and not pd.isna(karaoke_text):
            try:
                word_timestamps = calculate_word_timestamps(karaoke_text, mp3_duration)
                if not word_timestamps: raise ValueError("Không thể tạo timestamp.")
                ANIM_DURATION, FONT_SIZE, MAX_CHARS_PER_LINE, Y_POS_1, Y_POS_2 = 0.4, 65, 38, 1920 - 400, 1920 - 300
                processed_text = karaoke_text.replace('.', '.|||').replace(',', ',|||').replace('?', '?|||').replace('!', '!|||')
                segments_raw = [seg.strip() for seg in processed_text.split('|||') if seg.strip()]
                display_groups, i = [], 0
                while i < len(segments_raw):
                    s1 = segments_raw[i]
                    if len(s1) > MAX_CHARS_PER_LINE: display_groups.append([s1]); i += 1
                    elif i + 1 < len(segments_raw) and len(segments_raw[i+1]) <= MAX_CHARS_PER_LINE: display_groups.append([s1, segments_raw[i+1]]); i += 2
                    else: display_groups.append([s1]); i += 1

                current_word_index = 0
                for group in display_groups:
                    group_word_count = len(" ".join(group).split())
                    if group_word_count == 0: continue
                    start_time = word_timestamps[current_word_index]
                    next_idx = current_word_index + group_word_count
                    end_time = mp3_duration if next_idx >= len(word_timestamps) else (word_timestamps[next_idx] + ANIM_DURATION)
                    line1_raw, line2_raw = (group[0], group[1]) if len(group) > 1 else (group[0], "")
                    if len(group) == 1 and len(line1_raw) > MAX_CHARS_PER_LINE:
                        mid = len(line1_raw) // 2
                        bp = line1_raw.rfind(' ', 0, mid)
                        if bp == -1: bp = line1_raw.find(' ', mid)
                        if bp != -1: line1_raw, line2_raw = line1_raw[:bp], line1_raw[bp+1:]

                    local_t_in, fade_out_start = f"(t-{start_time})", end_time - ANIM_DURATION
                    local_t_out = f"(t-{fade_out_start})"
                    alpha_expr = f"'if(lt({local_t_in},{ANIM_DURATION}),{local_t_in}/{ANIM_DURATION},if(gt(t,{fade_out_start}),1-({local_t_out}/{ANIM_DURATION}),1))'"
                    karaoke_style = f"fontfile='{escaped_font_path}':fontcolor=white:borderw=3:bordercolor=black@0.9:shadowx=0:shadowy=0:shadowcolor=black@0.7:fontsize={FONT_SIZE}"
                    escaped_l1 = line1_raw.replace("'", r"'\\''").replace(":", r"\\:").replace("%", r"\\%")
                    all_text_filters.append(f"drawtext=text='{escaped_l1}':{karaoke_style}:x=(w-text_w)/2:y={Y_POS_1}:alpha={alpha_expr}:enable='between(t,{start_time},{end_time})'")
                    if line2_raw:
                        escaped_l2 = line2_raw.replace("'", r"'\\''").replace(":", r"\\:").replace("%", r"\\%")
                        all_text_filters.append(f"drawtext=text='{escaped_l2}':{karaoke_style}:x=(w-text_w)/2:y={Y_POS_2}:alpha={alpha_expr}:enable='between(t,{start_time},{end_time})'")
                    current_word_index += group_word_count
            except Exception as e:
                print(f"⚠️ Lỗi khi tạo phụ đề karaoke: {e}")

        # Lệnh FFmpeg cuối cùng
        filter_complex_parts = [
            f"[0:v]loop=loop=-1:size=1,setpts=PTS-STARTPTS,trim=duration={mp3_duration},scale=w=1080:h=1920:force_original_aspect_ratio=decrease,pad=1080:1920:(ow-iw)/2:(oh-ih)/2:color=black,setsar=1:1,fps=30[base_video];"
        ]
        text_filter_chain = ",".join(all_text_filters) if all_text_filters else ""
        final_video_chain = f"[base_video]{text_filter_chain},format=yuv420p[final_video]" if text_filter_chain else "[base_video]format=yuv420p[final_video]"
        filter_complex_parts.append(final_video_chain)

        ffmpeg_cmd = [
            'ffmpeg', '-y', '-i', image_path, '-i', mp3_path,
            '-filter_complex', "".join(filter_complex_parts),
            '-map', '[final_video]', '-map', '1:a',
            '-c:v', 'libx264', '-preset', 'medium', '-crf', '23',
            '-c:a', 'aac', '-b:a', '128k',
            '-t', str(mp3_duration), '-s', '1080x1920',
            '-pix_fmt', 'yuv420p', '-movflags', '+faststart', full_output_path
        ]

        process = await asyncio.create_subprocess_exec(*ffmpeg_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        _, stderr = await process.communicate()
        if process.returncode != 0:
            raise subprocess.CalledProcessError(process.returncode, ffmpeg_cmd, stderr=stderr)
        return full_output_path

    except Exception as e:
        print(f"❌ Lỗi nghiêm trọng khi tạo video: {e}")
        if isinstance(e, subprocess.CalledProcessError):
            print(f"FFMPEG stderr: {e.stderr.decode('utf-8', errors='ignore')}")
        return None

async def add_audio_to_video(video_path: str, mp3_path: str) -> str | None:
    """Ghép nhạc nền vào video, giữ âm thanh gốc."""
    output_filename = f"video_with_bgm_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.mp4"
    output_path = os.path.join(TEMP_PATH, output_filename)
    ffmpeg_cmd = [
        'ffmpeg', '-y', '-i', video_path, '-stream_loop', '-1', '-i', mp3_path,
        '-filter_complex', "[0:a]volume=1.0[a0];[1:a]volume=0.3[a1];[a0][a1]amix=inputs=2:duration=first[aout]",
        '-map', '0:v', '-map', '[aout]',
        '-c:v', 'copy', '-c:a', 'aac', '-b:a', '192k',
        '-shortest', output_path
    ]
    try:
        process = await asyncio.create_subprocess_exec(*ffmpeg_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        _, stderr = await process.communicate()
        if process.returncode != 0:
            raise subprocess.CalledProcessError(process.returncode, ffmpeg_cmd, stderr=stderr)
        return output_path
    except Exception as e:
        print(f"❌ Lỗi FFmpeg khi ghép nhạc nền: {e}")
        if isinstance(e, subprocess.CalledProcessError):
            print(f"FFMPEG stderr: {e.stderr.decode('utf-8', errors='ignore')}")
        return None

# --- CÁC HÀM XỬ LÝ YOUTUBE ---
async def generate_youtube_metadata(content: str, excel_row: int):
    """Tạo tiêu đề, mô tả, tags và lưu vào Excel."""
    try:
        prompt = (f"Dựa vào nội dung sau, hãy tạo Title (dưới 100 ký tự), Description (2-4 câu), và Tags (5-7 tags, cách nhau bởi dấu phẩy) cho video YouTube. "
                  f"Định dạng trả về:\nTITLE: [Nội dung]\nDESCRIPTION: [Nội dung]\nTAGS: [Nội dung]\n\nNỘI DUNG: \"{content}\"")
        response = await generate_with_gemini_auto_retry(prompt)
        yt_data = {}
        for line in response.text.strip().split('\n'):
            if line.startswith("TITLE:"): yt_data['title'] = line.replace("TITLE:", "").strip()
            elif line.startswith("DESCRIPTION:"): yt_data['description'] = line.replace("DESCRIPTION:", "").strip()
            elif line.startswith("TAGS:"): yt_data['tags'] = line.replace("TAGS:", "").strip()
        await update_excel_cell("AutoGen", f"J{excel_row}", yt_data.get('title', ''))
        await update_excel_cell("AutoGen", f"K{excel_row}", yt_data.get('description', ''))
        await update_excel_cell("AutoGen", f"L{excel_row}", yt_data.get('tags', ''))
    except Exception as e:
        print(f"⚠️ Không thể tạo metadata cho video hàng {excel_row}: {e}")

async def get_youtube_credentials(account_number: int, client_secret_path: str, context: ContextTypes.DEFAULT_TYPE) -> Credentials | None:
    """
    Lấy credentials cho YouTube, ưu tiên file token đã có và tự động refresh.
    """
    chat_id = context.user_data.get('chat_id')
    TOKEN_PICKLE_FILE = os.path.join(YTB_ACCOUNT_PATH, f'token_youtube_account_{account_number}.pickle')
    credentials = None

    if not os.path.exists(client_secret_path):
        await context.bot.send_message(chat_id, f"❌ Lỗi: Không tìm thấy file client secret `{client_secret_path}` được định nghĩa trong Excel cho tài khoản {account_number}.")
        return None

    if os.path.exists(TOKEN_PICKLE_FILE):
        try:
            with open(TOKEN_PICKLE_FILE, 'rb') as token:
                credentials = pickle.load(token)
        except Exception as e:
            await context.bot.send_message(chat_id, f"❌ Lỗi: File token cho tài khoản {account_number} bị hỏng. Vui lòng tạo lại và upload file mới. Lỗi: {e}")
            return None

    if credentials and credentials.expired and credentials.refresh_token:
        try:
            print(f"⏳ Token cho tài khoản {account_number} đã hết hạn. Đang làm mới...")
            credentials.refresh(Request())
            print(f"✅ Token cho tài khoản {account_number} đã được làm mới thành công.")
            # Lưu lại token đã làm mới
            with open(TOKEN_PICKLE_FILE, 'wb') as token:
                pickle.dump(credentials, token)
        except Exception as refresh_error:
            await context.bot.send_message(chat_id, f"⚠️ Lỗi: Không thể làm mới token cho tài khoản {account_number}. Credentials có thể đã bị thu hồi. Vui lòng xác thực lại thủ công ở máy local và upload file token mới. Lỗi: {refresh_error}")
            return None

    if not credentials or not credentials.valid:
        await context.bot.send_message(chat_id, f"❌ Lỗi: Không có file token hợp lệ cho tài khoản {account_number}. Vui lòng chạy bot ở máy local để xác thực và upload file `{os.path.basename(TOKEN_PICKLE_FILE)}` lên thư mục YTB/Account/.")
        return None

    return credentials

async def upload_to_youtube(account_number: int, video_path: str, client_secret_path: str, excel_row: int, context: ContextTypes.DEFAULT_TYPE):
    """Xác thực và upload video lên YouTube."""
    chat_id = context.user_data.get('chat_id')
    if not chat_id: return False

    if not os.path.exists(video_path):
        await context.bot.send_message(chat_id, f"Lỗi upload: File video '{video_path}' không tồn tại."); return False

    credentials = await get_youtube_credentials(account_number, client_secret_path, context)
    if not credentials:
        return False # Lỗi đã được báo cáo trong hàm get_youtube_credentials

    try:
        progress_msg = await context.bot.send_message(chat_id, f"✅ Bắt đầu upload video (Hàng {excel_row}) lên tài khoản {account_number}...")
        youtube = build('youtube', 'v3', credentials=credentials)
        video_title = await read_excel_cell("AutoGen", f"J{excel_row}") or f"Video {excel_row - 1}"
        video_description = await read_excel_cell("AutoGen", f"K{excel_row}") or ""
        video_tags_str = await read_excel_cell("AutoGen", f"L{excel_row}") or ""
        video_tags = [tag.strip() for tag in video_tags_str.split(',') if tag.strip()]

        body = {'snippet': {'title': video_title, 'description': video_description, 'tags': video_tags, 'categoryId': '22'},
                'status': {'privacyStatus': 'public', 'selfDeclaredMadeForKids': False}}
        media = MediaFileUpload(video_path, chunksize=-1, resumable=True)
        request = youtube.videos().insert(part=",".join(body.keys()), body=body, media_body=media)
        response, last_progress = None, -1

        while response is None:
            status, response = await asyncio.to_thread(request.next_chunk)
            if status:
                progress = int(status.progress() * 100)
                if progress > last_progress:
                    try:
                        await progress_msg.edit_text(f"Đang upload... {progress}% (Hàng {excel_row}, TK {account_number})")
                        last_progress = progress
                    except telegram.error.BadRequest:
                        pass
        video_id = response.get('id')
        await context.bot.send_message(chat_id, f"🎉 Upload thành công! (Hàng {excel_row})\nLink: https://www.youtube.com/watch?v={video_id}")
        return True
    except Exception as e:
        await context.bot.send_message(chat_id, f"❌ Lỗi khi upload video hàng {excel_row} (TK {account_number}): {e}"); return False

# --- QUY TRÌNH CHÍNH (BATCH PROCESSING) ---
async def batch_process_autogen_videos(chat_id: int, context: ContextTypes.DEFAULT_TYPE):
    """Hàm chạy nền để tự động tạo và upload hàng loạt video."""
    num_videos = context.user_data.get('autogen_video_count', 0)
    should_upload = context.user_data.get('autogen_upload_yt', False)
    num_yt_accounts = context.user_data.get('autogen_yt_account_count', 0)
    image_source = context.user_data.get('autogen_image_source', 'auto')

    if num_videos == 0: return

    await context.bot.send_message(chat_id, f"🚀 **Bắt đầu quy trình Auto Gen cho {num_videos} video...**\nNguồn ảnh: {'Tự tạo' if image_source == 'auto' else 'Dùng sẵn'}\nUpload YouTube: {'Có' if should_upload else 'Không'}", parse_mode="Markdown")

    try:
        df_input = pd.read_excel(EXCEL_FILE_PATH, sheet_name='Input', header=None)
        autogen_vertexai_model = None
        image_ideas = []
        if image_source == 'auto':
            autogen_vertexai_model = ImageGenerationModel.from_pretrained(MODALNAME)
            image_ideas = df_input.iloc[1:, 14].dropna().astype(str).tolist()
            if not image_ideas: raise ValueError("Cột ý tưởng ảnh (O) trong sheet 'Input' bị trống.")

        mp3_themes = df_input.iloc[1:, 15].dropna().astype(str).tolist()
        mp3_topics = df_input.iloc[1:, 16].dropna().astype(str).tolist()
        if not all([mp3_themes, mp3_topics]): raise ValueError("Cột chủ đề MP3 (P, Q) bị trống.")

    except Exception as e:
        await context.bot.send_message(chat_id, f"❌ Lỗi khi đọc dữ liệu nguồn: {e}"); return

    success_count, fail_count = 0, 0
    start_row = 2
    for i in range(num_videos):
        current_row = start_row + i
        video_info = f"Video {i + 1}/{num_videos} (Hàng {current_row})"
        try:
            await update_excel_cell("AutoGen", f"A{current_row}", "Inprogress")
            await context.bot.send_message(chat_id, f"--- ⚙️ Đang xử lý {video_info} ---")

            # 1. Xử lý ảnh
            image_path = ""
            if image_source == 'common':
                available_images = [f for f in os.listdir(COMMON_IMAGE_PATH) if f.lower().endswith(('.png', '.jpg', '.jpeg'))]
                if not available_images: raise ValueError(f"Thư mục '{COMMON_IMAGE_PATH}' rỗng.")
                image_path = os.path.join(COMMON_IMAGE_PATH, random.choice(available_images))
                await update_excel_cell("AutoGen", f"R{current_row}", "Common Image")
            else: # auto
                idea = random.choice(image_ideas)
                prompt = await enhance_prompt(idea)
                if not prompt: raise ValueError("Không thể tạo prompt ảnh.")
                response = autogen_vertexai_model.generate_images(prompt=prompt, number_of_images=1, aspect_ratio="9:16")
                if not response.images: raise ValueError("Không thể tạo ảnh từ Vertex AI.")
                image_path = os.path.join(IMAGE_SAVE_PATH, f"autogen_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
                response.images[0].save(image_path)
                await update_excel_cell("AutoGen", f"R{current_row}", prompt)
            await update_excel_cell("AutoGen", f"B{current_row}", image_path)

            # 2. Tạo MP3 và phụ đề
            full_topic = f"{random.choice(mp3_themes)} về {random.choice(mp3_topics)}"
            mp3_prompt = (
                f"Bạn là một người kể chuyện chữa lành, sử dụng lời Phật dạy để soi đường cho những tâm hồn đang gặp khó khăn. Giọng văn của bạn vừa sâu sắc, vừa gần gũi, hiện đại và chạm đến trái tim người nghe.\n"
                f"Nhiệm vụ của bạn là tạo một bài đọc sâu lắng về chủ đề: \"{full_topic}\".\n\n"
                f"YÊU CẦU CỐT LÕI:\n"
                f"1. **Câu Mở Đầu (Hook) Đột Phá:** Bắt đầu bằng một câu hỏi trực diện, lời khẳng định trái ngược, hoặc vẽ ra một bối cảnh quen thuộc để thu hút người nghe ngay lập tức. Ngắn gọn dưới 15 từ.\n"
                f"2. **Phát triển nội dung:** Dẫn dắt vào lời dạy của Đức Phật một cách tự nhiên. Dùng ngôn từ từ bi, không phán xét, kết hợp ẩn dụ để chữa lành. Luôn giữ văn phong gần gũi, đừng quá giáo điều.\n"
                f"3. **Câu Kết Kêu Gọi (Call to Action):** Kết thúc bằng một lời khuyến tu, kêu gọi gieo duyên lành (ví dụ: 'Hãy cùng gieo duyên bình luận 'Nam Mô A Di Đà Phật''), hoặc mời gọi theo dõi kênh.\n"
                f"4. **Định dạng & Độ dài:** Tổng độ dài khoảng 300 từ. Chỉ trả về phần văn bản hoàn chỉnh, không có tiêu đề, không gạch đầu dòng."
            )
            mp3_response = await generate_with_gemini_auto_retry(mp3_prompt)
            mp3_content = mp3_response.text.strip()
            mp3_path = await convert_text_to_mp3(mp3_content)
            if not mp3_path: raise ValueError("Không thể tạo file MP3.")
            await update_excel_cell("AutoGen", f"C{current_row}", mp3_content)
            await update_excel_cell("AutoGen", f"F{current_row}", mp3_path)
            summary_lines = await summarize_text_for_video(mp3_content, current_row)

            # 3. Tạo video
            final_video_path = await generate_video(image_path, mp3_path, summary_lines[0], summary_lines[1], mp3_content)
            if not final_video_path: raise ValueError("Không thể tạo file MP4.")

            if image_source == 'common':
                try: os.remove(image_path)
                except OSError as e: await context.bot.send_message(chat_id, f"⚠️ Lỗi khi xóa ảnh {image_path}: {e}")

            await update_excel_cell("AutoGen", f"G{current_row}", final_video_path)
            await context.bot.send_message(chat_id, f"✅ Tạo thành công {video_info}. Đang gửi file...")
            try:
                with open(final_video_path, 'rb') as vf:
                    await context.bot.send_video(chat_id, video=vf, caption=f"Video của bạn: {video_info}", write_timeout=120, connect_timeout=120)
            except Exception as e:
                await context.bot.send_message(chat_id, f"⚠️ Lỗi khi gửi file {video_info}: {e}\nĐường dẫn: `{final_video_path}`", parse_mode="Markdown")

            # 4. Upload YouTube
            if should_upload and num_yt_accounts > 0:
                account_to_use = random.randint(1, num_yt_accounts)
                account_row_in_ytb = account_to_use + 1
                await generate_youtube_metadata(mp3_content, current_row)
                video_with_bgm = await add_audio_to_video(final_video_path, YTB_MP3_BG_PATH)
                video_to_upload = video_with_bgm if video_with_bgm else final_video_path
                secret_path = await read_excel_cell("YTB", f"A{account_row_in_ytb}")
                if secret_path:
                    # Chuyển đường dẫn tương đối trong excel thành đường dẫn tuyệt đối
                    full_secret_path = os.path.join(BASE_DIR, secret_path)
                    await upload_to_youtube(account_to_use, video_to_upload, full_secret_path, current_row, context)
                else:
                    await context.bot.send_message(chat_id, f"Lỗi upload {video_info}: Không tìm thấy đường dẫn client secret trong Excel (Sheet YTB, ô A{account_row_in_ytb}).")

            await update_excel_cell("AutoGen", f"A{current_row}", "Finished")
            success_count += 1

        except Exception as e:
            await update_excel_cell("AutoGen", f"A{current_row}", f"Error: {e}")
            fail_count += 1
            await context.bot.send_message(chat_id, f"❌ Lỗi khi xử lý {video_info}: {e}")

    summary = f"📊 **BÁO CÁO AUTO GEN HOÀN TẤT** 📊\n\n- ✅ Thành công: {success_count}\n- ❌ Thất bại: {fail_count}"
    await context.bot.send_message(chat_id, summary, parse_mode="Markdown")

# --- TELEGRAM HANDLERS ---
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Gửi tin nhắn chào mừng và menu chính."""
    context.user_data.clear()
    context.user_data['chat_id'] = update.message.chat_id
    await update.message.reply_text(
        "👋 Chào bạn! Tôi là Bot Auto Gen Video.\n\n"
        "Nhấn nút bên dưới để bắt đầu quá trình tạo video hàng loạt.",
        reply_markup=MAIN_MENU_KEYBOARD
    )
    context.user_data['state'] = MAIN_MENU_STATE

async def handle_callback_query(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Xử lý các lựa chọn từ inline keyboard."""
    query = update.callback_query
    await query.answer()
    data = query.data
    chat_id = query.message.chat_id
    context.user_data['chat_id'] = chat_id
    state = context.user_data.get('state', MAIN_MENU_STATE)

    if data == "start_autogen":
        await query.edit_message_text(
            "🚀 **Chức năng Auto Gen**\n\nBạn muốn xử lý ảnh theo cách nào?",
            reply_markup=AUTOGEN_IMAGE_SOURCE_KEYBOARD,
            parse_mode="Markdown"
        )
        context.user_data['state'] = AUTOGEN_CHOOSE_IMAGE_SOURCE_STATE
    elif state == AUTOGEN_CHOOSE_IMAGE_SOURCE_STATE:
        context.user_data['autogen_image_source'] = 'auto' if data == 'autogen_img_auto' else 'common'
        await query.edit_message_text("Bạn muốn tự động tạo bao nhiêu video?", reply_markup=AUTOGEN_VIDEO_COUNT_KEYBOARD)
        context.user_data['state'] = AUTOGEN_ASK_VIDEO_COUNT_STATE
    elif state == AUTOGEN_ASK_VIDEO_COUNT_STATE:
        video_count = int(data.replace("autogen_count_", ""))
        context.user_data['autogen_video_count'] = video_count
        await query.edit_message_text(f"Đã chọn tạo {video_count} video.\n\nBạn có muốn tự động upload lên YouTube sau khi tạo xong không?", reply_markup=AUTOGEN_YT_UPLOAD_CONFIRM_KEYBOARD)
        context.user_data['state'] = AUTOGEN_ASK_YT_UPLOAD_CONFIRM_STATE
    elif state == AUTOGEN_ASK_YT_UPLOAD_CONFIRM_STATE:
        if data == 'autogen_yt_yes':
            context.user_data['autogen_upload_yt'] = True
            await query.edit_message_text("Bạn muốn upload xoay vòng trên bao nhiêu tài khoản YouTube?", reply_markup=AUTOGEN_YT_ACCOUNT_COUNT_KEYBOARD)
            context.user_data['state'] = AUTOGEN_ASK_YT_ACCOUNT_COUNT_STATE
        else: # No
            context.user_data['autogen_upload_yt'] = False
            video_count = context.user_data.get('autogen_video_count', 0)
            await query.edit_message_text(f"✅ Đã ghi nhận. Bắt đầu quá trình tạo {video_count} video mà không upload.\n\nQuá trình sẽ chạy ngầm, tôi sẽ thông báo khi hoàn tất.")
            context.user_data['state'] = MAIN_MENU_STATE
            asyncio.create_task(batch_process_autogen_videos(chat_id, context))
    elif state == AUTOGEN_ASK_YT_ACCOUNT_COUNT_STATE:
        account_count = int(data.replace("autogen_yt_acc_", ""))
        context.user_data['autogen_yt_account_count'] = account_count
        await update_excel_cell("AutoGen", "S1", str(account_count))
        video_count = context.user_data.get('autogen_video_count', 0)
        await query.edit_message_text(f"✅ Đã ghi nhận. Bắt đầu quá trình tạo {video_count} video và upload ngẫu nhiên trên {account_count} tài khoản.\n\nQuá trình sẽ chạy ngầm, tôi sẽ thông báo khi hoàn tất.")
        context.user_data['state'] = MAIN_MENU_STATE
        asyncio.create_task(batch_process_autogen_videos(chat_id, context))

# --- HÀM CHẠY BOT CHÍNH ---
def main():
    """Hàm chính để khởi chạy bot."""
    if not asyncio.run(setup_bot()):
        return

    application = Application.builder().token(TELEGRAM_BOT_TOKEN).build()

    application.add_handler(CommandHandler("start", start))
    application.add_handler(CallbackQueryHandler(handle_callback_query))

    print("✅ Bot đã sẵn sàng nhận lệnh. Nhấn Ctrl+C để dừng.")
    application.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == '__main__':
    main()