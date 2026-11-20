"""Download the headcount models into models/ and verify them.

Only model weights are downloaded; no photos or data are sent anywhere.

  YuNet face detector   - MIT licence        - github.com/opencv/opencv_zoo
  YOLOX-L person model  - Apache-2.0 licence - github.com/Megvii-BaseDetection/YOLOX
  Gender classifier     - Apache-2.0 licence - huggingface.co/dima806/fairface_gender_image_detection
                          (ViT-B/16, trained on FairFace, CC BY 4.0). Downloaded as weights;
                          convert once to ONNX with export_gender_model.py.
"""

import hashlib
import urllib.request
from pathlib import Path

GENDER_REPO = ("https://huggingface.co/dima806/fairface_gender_image_detection/resolve/"
               "a8e129dc622dafa08bd2ee2e0fd05759850ae14e")

MODELS = {
    "face_detection_yunet_2023mar.onnx": (
        "https://github.com/opencv/opencv_zoo/raw/main/models/face_detection_yunet/face_detection_yunet_2023mar.onnx",
        "8f2383e4dd3cfbb4553ea8718107fc0423210dc964f9f4280604804ed2552fa4"),
    "yolox_l.onnx": (
        "https://github.com/Megvii-BaseDetection/YOLOX/releases/download/0.1.1rc0/yolox_l.onnx",
        "7860ae79de6c89a3c1eb72ae9a2756c0ccfbe04b7791bb5880afabd97855a411"),
    # Pinned to a fixed revision of the model repository.
    "gender_vit/config.json": (
        f"{GENDER_REPO}/config.json",
        "2db5b8893342670b8826cb5cc03268325ed85f45dfee1f50897cc33fd794f3f7"),
    "gender_vit/preprocessor_config.json": (
        f"{GENDER_REPO}/preprocessor_config.json",
        "a34861a24e781942424ad790b82bc99348404a2e64ea882de88c40905851698d"),
    "gender_vit/model.safetensors": (
        f"{GENDER_REPO}/model.safetensors",
        "311bf7c7de91b9dcde135c4788a634cae812240543afd5bff1c905440ec219cb"),
    "LICENSE_yunet.txt": ("https://raw.githubusercontent.com/opencv/opencv_zoo/main/models/face_detection_yunet/LICENSE", None),
    "LICENSE_yolox.txt": ("https://raw.githubusercontent.com/Megvii-BaseDetection/YOLOX/main/LICENSE", None),
}


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    out_dir = Path(__file__).with_name("models")
    out_dir.mkdir(exist_ok=True)
    for name, (url, expected) in MODELS.items():
        path = out_dir / name
        path.parent.mkdir(exist_ok=True)
        if path.exists() and (expected is None or sha256(path) == expected):
            print(f"ok       {name}")
            continue
        print(f"download {name} ...")
        urllib.request.urlretrieve(url, path)
        if expected and sha256(path) != expected:
            path.unlink()
            raise SystemExit(f"Checksum mismatch for {name}; file removed. Try again or download manually from {url}")
        print(f"ok       {name}")
    if not (out_dir / "gender_vit" / "gender_vit.onnx").is_file():
        print("\nOne more step for the male/female split: python export_gender_model.py (see its notes).")


if __name__ == "__main__":
    main()
