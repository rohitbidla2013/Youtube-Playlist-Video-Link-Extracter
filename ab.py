from pytube import Playlist
from openpyxl import Workbook

# Playlist URL
playlist_url = "https://www.youtube.com/playlist?list=PL2aGna8_OKrkhn7wr3qXVMVxDw_AqMqpP"
pl = Playlist(playlist_url)

# Create Excel workbook
wb = Workbook()
ws = wb.active
ws.title = "YouTube Playlist"
ws.append(["Title", "Link"])

# Go through playlist videos
for url in pl.video_urls:
    try:
        yt = pl.yt_init(url)   # initialize video object
        title = yt.title
    except:
        title = "Unknown Title"
    ws.append([title, url])

# Save to Excel
wb.save("playlist_videos.xlsx")
print("✅ Saved playlist_videos.xlsx successfully!")
