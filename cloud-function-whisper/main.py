"""
Cloud Function: Google Meet録画 → Whisper API文字起こし

Google Driveの指定フォルダにある動画ファイル(.mp4/.webm)を検出し、
音声を抽出 → Whisper APIで高精度文字起こし → 結果を.txtとしてDriveに保存する。

Cloud Scheduler（15分間隔）から呼ばれることを想定。
"""

import os
import io
import math
import tempfile
import subprocess
import json
import functions_framework
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaFileUpload
import openai

# ===================================================================
# 設定
# ===================================================================

OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY", "")
DRIVE_FOLDER_ID = os.environ.get("DRIVE_FOLDER_ID", "")
WHISPER_MODEL = os.environ.get("WHISPER_MODEL", "whisper-1")

# Whisper APIの最大ファイルサイズ (25MB)
MAX_CHUNK_SIZE_MB = 24

# 文字起こし対象のMIMEタイプ
TARGET_MIME_TYPES = [
    "video/mp4",
    "video/webm",
    "video/x-matroska",
    "audio/mpeg",
    "audio/mp4",
    "audio/wav",
    "audio/webm",
    "audio/ogg",
]

# スキルプラス固有用語（Whisper精度向上用プロンプト）
WHISPER_PROMPT = (
    "スキルプラス、アドネス、SkillPlus、Addness、"
    "Dify、Cursor、カーソル、ChatGPT、Claude、クロード、"
    "SNS運用代行、SNSマーケティング、Instagram、インスタ、TikTok、"
    "クラウドワークス、ランサーズ、ココナラ、"
    "Webデザイン、LP、ランディングページ、Canva、Figma、"
    "ゴール設定、ロードマップ、アクションプラン、1on1、ワンオンワン、面談、"
    "SPS、STD、ELT、PRM、"
    "受講生サイト、サクセスラーニング、success-learning、"
    "月報、学習進捗、受講コース、プラン変更、"
    "小笠原、"  # スタッフ名を追加していく
)


# ===================================================================
# エントリポイント
# ===================================================================

@functions_framework.http
def transcribe_interviews(request):
    """Cloud Functionのエントリポイント（HTTP トリガー）"""
    if not OPENAI_API_KEY:
        return json.dumps({"error": "OPENAI_API_KEY is not set"}), 500

    if not DRIVE_FOLDER_ID:
        return json.dumps({"error": "DRIVE_FOLDER_ID is not set"}), 500

    drive_service = get_drive_service()

    # 処理済みフォルダを取得 or 作成
    processed_folder_id = get_or_create_subfolder(
        drive_service, DRIVE_FOLDER_ID, "処理済み"
    )

    # フォルダ内の動画/音声ファイルを取得
    files = list_target_files(drive_service, DRIVE_FOLDER_ID)

    if not files:
        return json.dumps({"status": "ok", "message": "No new files to process"}), 200

    results = []
    for file_info in files:
        try:
            result = process_single_file(
                drive_service, file_info, processed_folder_id
            )
            results.append(result)
        except Exception as e:
            error_msg = f"Error processing {file_info['name']}: {str(e)}"
            print(error_msg)
            results.append({"file": file_info["name"], "status": "error", "error": str(e)})

    return json.dumps({"status": "ok", "processed": results}, ensure_ascii=False), 200


# ===================================================================
# Google Drive 操作
# ===================================================================

def get_drive_service():
    """Google Drive APIサービスを構築する"""
    # Cloud Functions環境ではデフォルトのサービスアカウントが使用される
    # ローカルテスト時は GOOGLE_APPLICATION_CREDENTIALS 環境変数を設定する
    creds_path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS")
    if creds_path:
        creds = service_account.Credentials.from_service_account_file(
            creds_path,
            scopes=["https://www.googleapis.com/auth/drive"],
        )
    else:
        import google.auth
        creds, _ = google.auth.default(
            scopes=["https://www.googleapis.com/auth/drive"]
        )

    return build("drive", "v3", credentials=creds)


def list_target_files(drive_service, folder_id):
    """指定フォルダ内の文字起こし対象ファイルを一覧する"""
    mime_conditions = " or ".join(
        [f"mimeType='{mt}'" for mt in TARGET_MIME_TYPES]
    )
    query = f"'{folder_id}' in parents and ({mime_conditions}) and trashed=false"

    response = (
        drive_service.files()
        .list(q=query, fields="files(id, name, mimeType, size, createdTime)")
        .execute()
    )
    return response.get("files", [])


def download_file(drive_service, file_id, dest_path):
    """Driveファイルをローカルにダウンロードする"""
    request = drive_service.files().get_media(fileId=file_id)
    with open(dest_path, "wb") as f:
        downloader = MediaIoBaseDownload(f, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()


def upload_text_file(drive_service, folder_id, file_name, text_content):
    """テキストファイルをDriveにアップロードする"""
    with tempfile.NamedTemporaryFile(mode="w", suffix=".txt", delete=False, encoding="utf-8") as f:
        f.write(text_content)
        tmp_path = f.name

    try:
        file_metadata = {
            "name": file_name,
            "parents": [folder_id],
            "mimeType": "text/plain",
        }
        media = MediaFileUpload(tmp_path, mimetype="text/plain")
        uploaded = (
            drive_service.files()
            .create(body=file_metadata, media_body=media, fields="id,webViewLink")
            .execute()
        )
        return uploaded
    finally:
        os.unlink(tmp_path)


def move_file_to_folder(drive_service, file_id, target_folder_id):
    """ファイルを別のフォルダに移動する"""
    file = drive_service.files().get(fileId=file_id, fields="parents").execute()
    previous_parents = ",".join(file.get("parents", []))
    drive_service.files().update(
        fileId=file_id,
        addParents=target_folder_id,
        removeParents=previous_parents,
    ).execute()


def get_or_create_subfolder(drive_service, parent_id, folder_name):
    """サブフォルダを取得 or 作成する"""
    query = (
        f"'{parent_id}' in parents and "
        f"name='{folder_name}' and "
        f"mimeType='application/vnd.google-apps.folder' and "
        f"trashed=false"
    )
    response = drive_service.files().list(q=query, fields="files(id)").execute()
    files = response.get("files", [])

    if files:
        return files[0]["id"]

    folder_metadata = {
        "name": folder_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id],
    }
    folder = drive_service.files().create(body=folder_metadata, fields="id").execute()
    return folder["id"]


# ===================================================================
# 音声処理
# ===================================================================

def extract_audio(input_path, output_path):
    """動画ファイルから音声をmp3として抽出する (ffmpeg使用)"""
    cmd = [
        "ffmpeg", "-i", input_path,
        "-vn",                    # 映像を除去
        "-acodec", "libmp3lame",  # MP3エンコード
        "-ab", "64k",             # 64kbps（文字起こしには十分な品質）
        "-ar", "16000",           # 16kHz（Whisper推奨）
        "-ac", "1",               # モノラル
        "-y",                     # 上書き
        output_path,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=600)
    if result.returncode != 0:
        raise RuntimeError(f"ffmpeg error: {result.stderr[:500]}")


def split_audio(audio_path, max_size_mb):
    """音声ファイルをmax_size_mb以下のチャンクに分割する"""
    file_size = os.path.getsize(audio_path)
    max_size = max_size_mb * 1024 * 1024

    if file_size <= max_size:
        return [audio_path]

    # 音声の長さを取得
    duration = get_audio_duration(audio_path)
    if duration <= 0:
        return [audio_path]

    # チャンク数を計算
    num_chunks = math.ceil(file_size / max_size)
    chunk_duration = duration / num_chunks

    chunks = []
    for i in range(num_chunks):
        start_time = i * chunk_duration
        chunk_path = audio_path.replace(".mp3", f"_chunk{i:03d}.mp3")

        cmd = [
            "ffmpeg", "-i", audio_path,
            "-ss", str(start_time),
            "-t", str(chunk_duration),
            "-acodec", "copy",
            "-y",
            chunk_path,
        ]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
        if result.returncode == 0:
            chunks.append(chunk_path)

    return chunks if chunks else [audio_path]


def get_audio_duration(audio_path):
    """音声ファイルの長さ（秒）を取得する"""
    cmd = [
        "ffprobe",
        "-v", "quiet",
        "-show_entries", "format=duration",
        "-of", "default=noprint_wrappers=1:nokey=1",
        audio_path,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
    try:
        return float(result.stdout.strip())
    except (ValueError, AttributeError):
        return 0


# ===================================================================
# Whisper API 文字起こし
# ===================================================================

def transcribe_audio(audio_path):
    """Whisper APIで音声ファイルを文字起こしする"""
    client = openai.OpenAI(api_key=OPENAI_API_KEY)

    with open(audio_path, "rb") as audio_file:
        response = client.audio.transcriptions.create(
            model=WHISPER_MODEL,
            file=audio_file,
            language="ja",
            prompt=WHISPER_PROMPT,
            response_format="text",
        )

    return response


def transcribe_with_chunks(audio_chunks):
    """複数のチャンクを順番に文字起こしして結合する"""
    transcriptions = []

    for i, chunk_path in enumerate(audio_chunks):
        print(f"Transcribing chunk {i + 1}/{len(audio_chunks)}: {chunk_path}")
        text = transcribe_audio(chunk_path)
        if text:
            transcriptions.append(text.strip())

    return "\n\n".join(transcriptions)


# ===================================================================
# メイン処理
# ===================================================================

def process_single_file(drive_service, file_info, processed_folder_id):
    """1つのファイルを処理する"""
    file_id = file_info["id"]
    file_name = file_info["name"]
    print(f"Processing: {file_name}")

    with tempfile.TemporaryDirectory() as tmp_dir:
        # 1. ファイルをダウンロード
        ext = os.path.splitext(file_name)[1] or ".mp4"
        input_path = os.path.join(tmp_dir, f"input{ext}")
        print(f"Downloading {file_name}...")
        download_file(drive_service, file_id, input_path)

        # 2. 音声を抽出（動画の場合）
        audio_path = os.path.join(tmp_dir, "audio.mp3")
        mime_type = file_info.get("mimeType", "")

        if mime_type.startswith("audio/"):
            audio_path = input_path
        else:
            print("Extracting audio...")
            extract_audio(input_path, audio_path)
            # 元の動画ファイルを削除（ディスク節約）
            os.unlink(input_path)

        # 3. 必要に応じてチャンク分割
        chunks = split_audio(audio_path, MAX_CHUNK_SIZE_MB)
        print(f"Split into {len(chunks)} chunk(s)")

        # 4. Whisper APIで文字起こし
        print("Transcribing with Whisper API...")
        transcription = transcribe_with_chunks(chunks)

        if not transcription:
            raise RuntimeError("Transcription returned empty result")

        # 5. 結果をDriveにアップロード
        base_name = os.path.splitext(file_name)[0]
        txt_file_name = f"{base_name}_文字起こし.txt"
        print(f"Uploading transcription: {txt_file_name}")
        uploaded = upload_text_file(
            drive_service, DRIVE_FOLDER_ID, txt_file_name, transcription
        )

        # 6. 元ファイルを処理済みフォルダに移動
        move_file_to_folder(drive_service, file_id, processed_folder_id)
        print(f"Done: {file_name} → {txt_file_name}")

        return {
            "file": file_name,
            "status": "ok",
            "transcription_file": txt_file_name,
            "transcription_length": len(transcription),
            "chunks": len(chunks),
        }
