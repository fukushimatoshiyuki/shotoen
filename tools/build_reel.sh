#!/usr/bin/env bash
# 松涛園 Instagram紹介リール(1080x1920 / 30fps)を生成する.
# 使い方: tools/build_reel.sh <作業ディレクトリ> <出力mp4>
set -euo pipefail
cd "$(dirname "$0")/.."
WORK=${1:?work dir}; OUT=${2:?output}
mkdir -p "$WORK/seg"
python3 tools/make_overlays.py "$WORK/ov"
ffmpeg -v error -y -ss 1 -i reel_15s_v2.mp4 -vf "crop=280:280:780:70" -frames:v 1 "$WORK/logo_src.png"
python3 tools/make_logo.py "$WORK/logo_src.png" "$WORK/ov/logo.png"

# name src start dur overlay zoom(開始→終了の拡大率)
SEGS=(
  "1 IMG_9106.mov 0.0 3.0 s1_open   1.00 1.08"
  "2 IMG_9105.mov 0.0 4.0 s2_bath   1.08 1.00"
  "3 IMG_9106.mov 3.0 2.2 s3_yawn   1.00 1.10"
  "4 IMG_8835.mov 0.0 3.2 s4_buffet 1.00 1.06"
  "5 IMG_8835.mov 3.4 4.5 s5_menu   1.06 1.00"
  "6 IMG_9105.mov 2.6 3.0 s6_end    1.00 1.06"
)
LIST="$WORK/seg/list.txt"; : > "$LIST"
for s in "${SEGS[@]}"; do
  read -r n src st dur ov z0 z1 <<<"$s"
  frames=$(python3 -c "print(round($dur*30))")
  # ゆっくりズーム(Ken Burns) → テロップをフェードイン → ロゴを右上に
  dark=""; [ "$ov" = s6_end ] && dark=",colorchannelmixer=rr=0.75:gg=0.75:bb=0.75"
  ffmpeg -v error -y -ss "$st" -t "$dur" -i "$src" \
    -loop 1 -t "$dur" -i "$WORK/ov/$ov.png" -loop 1 -t "$dur" -i "$WORK/ov/logo.png" \
    -filter_complex "
      [0:v]fps=30,scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,
        scale=2160:3840,zoompan=z='$z0+($z1-$z0)*on/$frames':x='iw/2-iw/zoom/2':y='ih/2-ih/zoom/2':d=1:s=1080x1920:fps=30,
        eq=saturation=1.12:contrast=1.03$dark,setsar=1[bg];
      [1:v]format=rgba,fade=in:st=0.2:d=0.35:alpha=1[t];
      [2:v]format=rgba,scale=190:190[l];
      [bg][t]overlay=0:0[a];[a][l]overlay=W-w-40:190,format=yuv420p[v]" \
    -map "[v]" -frames:v "$frames" -an -c:v libx264 -preset medium -crf 18 "$WORK/seg/$n.mp4"
  echo "file '$WORK/seg/$n.mp4'" >> "$LIST"
done
total=$(python3 -c "print(sum(float(s.split()[3]) for s in '''$(printf '%s\n' "${SEGS[@]}")'''.splitlines()))")
ffmpeg -v error -y -f concat -safe 0 -i "$LIST" \
  -vf "fade=in:st=0:d=0.3,fade=out:st=$(python3 -c "print($total-0.6)"):d=0.6" \
  -c:v libx264 -preset slow -crf 20 -profile:v high -pix_fmt yuv420p -movflags +faststart -an "$OUT"
echo "built $OUT (${total}s)"
