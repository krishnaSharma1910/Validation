"""One-time conversion of the gender classifier to ONNX (models/gender_vit/gender_vit.onnx).

Needs PyTorch and transformers, which the checker itself does not. Run it from a
separate, throwaway environment so they don't end up in the project's .venv:

    python -m venv work\\export_env
    work\\export_env\\Scripts\\pip install torch --index-url https://download.pytorch.org/whl/cpu
    work\\export_env\\Scripts\\pip install transformers safetensors onnx onnxruntime
    work\\export_env\\Scripts\\python export_gender_model.py
    rmdir /s /q work\\export_env

Run python download_models.py first (it fetches the weights). The export is
checked against PyTorch's own output before it is kept.
"""
from pathlib import Path

import numpy as np
import onnxruntime as ort
import torch
from transformers import ViTForImageClassification

folder = Path(__file__).with_name("models") / "gender_vit"
out = folder / "gender_vit.onnx"
model = ViTForImageClassification.from_pretrained(folder).eval()
x = torch.randn(2, 3, 224, 224)
torch.onnx.export(model, (x,), str(out), input_names=["pixel_values"], output_names=["logits"],
                  dynamic_axes={"pixel_values": {0: "batch"}, "logits": {0: "batch"}},
                  opset_version=17, dynamo=False)
with torch.no_grad():
    ref = model(pixel_values=x).logits.numpy()
got = ort.InferenceSession(str(out), providers=["CPUExecutionProvider"]).run(None, {"pixel_values": x.numpy()})[0]
diff = float(np.abs(got - ref).max())
if diff > 1e-3:
    out.unlink()
    raise SystemExit(f"Export differs from PyTorch by {diff}; file removed.")
print(f"ok  {out.name} (max difference from PyTorch {diff:.1e})")
