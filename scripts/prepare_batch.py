from __future__ import annotations

import argparse
import hashlib
import json
import re
from datetime import datetime
from pathlib import Path


IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
YEAR_PATTERN = re.compile(r"(20\d{2})")


def project_root() -> Path:
    return Path(__file__).resolve().parents[1]


def safe_filename(value: str) -> str:
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", value).strip()
    value = re.sub(r"\s+", "", value)
    return value or "未命名学校"


def fallback_school_from_stem(stem: str) -> str:
    value = YEAR_PATTERN.sub("", stem)
    value = re.sub(r"[-_（）()\[\]【】年月日\s]+$", "", value).strip()
    return safe_filename(value or stem)


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def relative(root: Path, path: Path) -> str:
    return path.resolve().relative_to(root.resolve()).as_posix()


def discover_images(root: Path, limit: int | None = None) -> list[Path]:
    input_dir = root / "input_images"
    input_dir.mkdir(parents=True, exist_ok=True)
    images = [
        path
        for path in input_dir.rglob("*")
        if path.is_file() and path.suffix.lower() in IMAGE_EXTENSIONS
    ]
    images.sort(key=lambda item: str(item.relative_to(input_dir)).lower())
    return images[:limit] if limit is not None else images


def build_manifest(root: Path, limit: int | None = None) -> dict:
    batch_id = datetime.now().strftime("%Y%m%d-%H%M%S")
    work_dir = root / "batch_work" / batch_id
    output_dir = root / "codex_output" / batch_id
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    tasks = []
    for image in discover_images(root, limit):
        sha256 = file_sha256(image)
        image_id = hashlib.sha256(f"{relative(root, image)}:{sha256}".encode("utf-8")).hexdigest()[:12]
        draft_dir = work_dir / "drafts" / image_id
        draft_dir.mkdir(parents=True, exist_ok=True)
        year_match = YEAR_PATTERN.search(image.stem)
        school_name = fallback_school_from_stem(image.stem)
        exam_year = year_match.group(1) if year_match else ""
        tasks.append(
            {
                "image_id": image_id,
                "image_path": relative(root, image),
                "image_sha256": sha256,
                "original_image_stem": image.stem,
                "school_name": school_name,
                "exam_year": exam_year,
                "position_name": "辅导员",
                "draft_dir": relative(root, draft_dir),
                "drafts": {
                    "exam_analysis": relative(root, draft_dir / "exam_analysis.md"),
                    "hot_topics": relative(root, draft_dir / "hot_topics.md"),
                },
                "outputs": {
                    "exam_analysis": "",
                    "hot_topics": "",
                },
            }
        )

    return {
        "schema_version": "recruitment-docs-v4-minimal",
        "batch_id": batch_id,
        "input_dir": "input_images",
        "work_dir": relative(root, work_dir),
        "output_dir": relative(root, output_dir),
        "total_images": len(tasks),
        "tasks": tasks,
    }


def save_manifest(root: Path, manifest: dict) -> tuple[Path, Path]:
    work_dir = root / manifest["work_dir"]
    manifest_path = work_dir / "manifest.json"
    latest_path = root / "batch_work" / "latest_manifest.json"
    latest_path.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(manifest, ensure_ascii=False, indent=2)
    manifest_path.write_text(text + "\n", encoding="utf-8")
    latest_path.write_text(text + "\n", encoding="utf-8")
    return manifest_path, latest_path


def main() -> int:
    parser = argparse.ArgumentParser(description="V4.0 扫描 input_images 并准备最小批次 manifest")
    parser.add_argument("--limit", type=int, default=None)
    args = parser.parse_args()

    root = project_root()
    manifest = build_manifest(root, args.limit)
    manifest_path, latest_path = save_manifest(root, manifest)

    print(f"批次：{manifest['batch_id']}")
    print(f"图片数：{manifest['total_images']}")
    print(f"草稿目录：{root / manifest['work_dir'] / 'drafts'}")
    print(f"输出目录：{root / manifest['output_dir']}")
    print(f"manifest：{manifest_path}")
    print(f"latest：{latest_path}")
    if manifest["total_images"] == 0:
        print("未发现图片：请把真题截图放入 input_images/ 后重新运行。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
