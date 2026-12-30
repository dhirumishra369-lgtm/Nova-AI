import subprocess
import tempfile
from pathlib import Path


def make_short_from_images(
    image_paths: list[str],
    output_file: str = "local_short_9x16.mp4",
    audio_file: str | None = None,
    seconds_per_image: int = 4,
) -> Path:
    if not image_paths:
        raise ValueError("Kam se kam 1 image chahiye.")

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        segments: list[Path] = []

        for i, img in enumerate(image_paths):
            seg = tmp_dir / f"seg_{i}.mp4"
            cmd = [
                "ffmpeg", "-y",
                "-loop", "1", "-t", str(seconds_per_image), "-i", str(img),
                "-vf", "scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,fps=30",
                "-c:v", "libx264", "-preset", "fast", "-crf", "23",
                "-pix_fmt", "yuv420p", "-an", str(seg),
            ]
            subprocess.run(cmd, check=True)
            segments.append(seg)

        concat_list = tmp_dir / "list.txt"
        concat_list.write_text(
            "\n".join(f"file '{p.as_posix()}'" for p in segments),
            encoding="utf-8",
        )

        merged = tmp_dir / "merged.mp4"
        subprocess.run(
            ["ffmpeg", "-y", "-f", "concat", "-safe", "0", "-i", str(concat_list), "-c", "copy", str(merged)],
            check=True,
        )

        out_path = Path(output_file)
        if audio_file and Path(audio_file).exists():
            subprocess.run(
                [
                    "ffmpeg", "-y",
                    "-i", str(merged),
                    "-i", str(audio_file),
                    "-c:v", "copy",
                    "-c:a", "aac", "-b:a", "192k",
                    "-shortest", str(out_path),
                ],
                check=True,
            )
        else:
            merged.replace(out_path)

        return out_path
