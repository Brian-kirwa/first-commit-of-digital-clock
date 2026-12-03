#youtube-dl.py
import os                              # used to create the download folder
from yt_dlp import YoutubeDL           # the downloader library

# ---------- 1. GET USER INPUT ----------
url = input("Paste the YouTube video URL: ").strip()

print("\nChoose format:")
print("1 = Video (MP4, best quality)")
print("2 = Audio only (MP3)")
choice = input("Enter 1 or 2: ").strip()

# ---------- 2. CREATE A FOLDER TO SAVE FILES ----------
save_folder = "downloads"
os.makedirs(save_folder, exist_ok=True)   # does nothing if the folder already exists

# ---------- 3. SET DOWNLOAD OPTIONS ----------
if choice == "2":
    # Audio only: grab the best audio and convert it to MP3
    options = {
        "format": "bestaudio/best",
        "outtmpl": f"{save_folder}/%(title)s.%(ext)s",   # file name = video title
        "postprocessors": [{
            "key": "FFmpegExtractAudio",                 # uses FFmpeg to extract audio
            "preferredcodec": "mp3",
            "preferredquality": "192",                   # 192 kbps
        }],
    }
else:
    # Video: best video + best audio, merged into one MP4 file
    options = {
        "format": "bestvideo+bestaudio/best",
        "merge_output_format": "mp4",
        "outtmpl": f"{save_folder}/%(title)s.%(ext)s",
    }

# Download only the single video, even if the link is inside a playlist.
# Change this to False if you want the whole playlist.
options["noplaylist"] = True

# ---------- 4. DOWNLOAD ----------
try:
    with YoutubeDL(options) as ydl:
        info = ydl.extract_info(url, download=True)      # fetches info and downloads
        print(f"\nDone! Saved '{info.get('title')}' in the '{save_folder}' folder.")
except Exception as error:
    # Typical causes: bad link, private/age-restricted video, no internet, outdated yt-dlp
    print(f"\nDownload failed: {error}")
    print("Tip: run 'pip install -U yt-dlp' to update, since YouTube changes often.")