"""Cắt 1 file MP3 cả bài thành từng câu: python3 split_audio.py bai.mp3 <so_cau> <thu_muc_ra>
Chọn (so_cau - 1) khoảng lặng dài nhất làm chỗ cắt, cắt ở giữa khoảng lặng."""
import re, subprocess, sys, os
src, n, out = sys.argv[1], int(sys.argv[2]), sys.argv[3]
os.makedirs(out, exist_ok=True)
log = subprocess.run(['ffmpeg', '-hide_banner', '-i', src, '-af', 'silencedetect=noise=-35dB:d=0.18', '-f', 'null', '-'], capture_output=True, text=True).stderr
starts = [float(x) for x in re.findall(r'silence_start: ([\d.]+)', log)]
ends = [float(x) for x in re.findall(r'silence_end: ([\d.]+)', log)]
dur = float(re.search(r'Duration: (\d+):(\d+):([\d.]+)', log).expand(r'\1*3600+\2*60+\3').split('*')[0]) if False else None
d = subprocess.run(['ffprobe', '-v', 'error', '-show_entries', 'format=duration', '-of', 'csv=p=0', src], capture_output=True, text=True).stdout
dur = float(d)
gaps = [(e - s, s, e) for s, e in zip(starts, ends) if s > 0.3 and e < dur - 0.3]
if len(gaps) < n - 1: sys.exit(f'Chỉ thấy {len(gaps)} khoảng lặng, cần {n-1}')
cuts = sorted((s + e) / 2 for _, s, e in sorted(gaps, reverse=True)[:n - 1])
pts = [0.0] + cuts + [dur]
for i in range(n):
    a, b = max(0, pts[i] - 0.05), pts[i + 1] + 0.05
    subprocess.run(['ffmpeg', '-y', '-hide_banner', '-loglevel', 'error', '-i', src, '-ss', f'{a:.3f}', '-to', f'{b:.3f}', '-af', 'silenceremove=start_periods=1:start_threshold=-40dB,areverse,silenceremove=start_periods=1:start_threshold=-40dB,areverse,adelay=120|120', '-ac', '1', '-b:a', '64k', os.path.join(out, f'{i+1}.mp3')], check=True)
    print(i + 1, f'{a:.2f}-{b:.2f}s')
