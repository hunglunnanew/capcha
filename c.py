import asyncio
import aiohttp
import base64
import io
import numpy as np
from PIL import Image
import os
import torch
from torchvision import transforms

URL = "https://api-identity.thisinh.thitotnghiepthpt.edu.vn/api/Captcha/GetCaptchaImage?choose=1"

IMG_DIR = "images"
OUTPUT_FILE = "captcha_full.txt"

MAX_TASKS = 10   # 🚀 tăng concurrency
SIM_THRESHOLD = 0.92

os.makedirs(IMG_DIR, exist_ok=True)

index = 0
headers = {"User-Agent": "Mozilla/5.0"}

# ⚡ GPU nếu có
device = torch.device("cuda" if torch.cuda.is_available() else "cpu")

transform = transforms.Compose([
    transforms.Resize((224, 224)),
    transforms.ToTensor()
])

# ⚡ load model 1 lần
model = torch.hub.load(
    'pytorch/vision:v0.10.0',
    'mobilenet_v2',
    pretrained=True
).to(device)

model.eval()

feature_extractor = torch.nn.Sequential(*list(model.children())[:-1]).to(device)

# ⚡ lưu vector dạng numpy array
seen_vectors = np.empty((0, 1280), dtype=np.float32)


def img_to_vec(img):
    img = transform(img).unsqueeze(0).to(device)

    with torch.no_grad():
        v = feature_extractor(img).flatten().cpu().numpy()

    v = v / np.linalg.norm(v)
    return v.astype(np.float32)


def check_duplicate(vec):
    global seen_vectors

    if len(seen_vectors) == 0:
        return 0.0, False

    # ⚡ cosine = dot product vì đã normalize
    sims = np.dot(seen_vectors, vec)

    max_sim = sims.max()
    return float(max_sim), max_sim > SIM_THRESHOLD


async def fetch(session):
    try:
        async with session.get(URL, headers=headers, timeout=5) as r:
            if r.status == 200:
                return await r.json()
    except:
        return None


sem = asyncio.Semaphore(MAX_TASKS)


async def worker(session, file):
    global index, seen_vectors

    async with sem:
        data = await fetch(session)
        if not data:
            return

        b64 = data.get("base64")
        code = data.get("captchaCode")

        if not b64:
            return

        index += 1
        current_id = index

        # ⚡ ghi file (KHÔNG flush liên tục)
        file.write(f"{current_id}|{code}|{b64}\n")

        img = Image.open(io.BytesIO(base64.b64decode(b64))).convert("RGB")

        vec = img_to_vec(img)
        sim, is_dup = check_duplicate(vec)

        if is_dup:
            print(f"🔁 DUP | {sim:.3f} | id={current_id}")
            return

        # ⚡ append nhanh bằng vstack
        seen_vectors = np.vstack([seen_vectors, vec])

        img.save(f"{IMG_DIR}/{current_id}.png")

        print(f"✅ NEW | id={current_id} | sim={sim:.3f} | code={code}")


async def main():
    connector = aiohttp.TCPConnector(limit=100)

    async with aiohttp.ClientSession(connector=connector) as session:
        with open(OUTPUT_FILE, "w", encoding="utf-8") as f:

            while True:
                tasks = [asyncio.create_task(worker(session, f)) for _ in range(MAX_TASKS)]
                await asyncio.gather(*tasks)

                # ⚡ flush theo batch
                f.flush()


if __name__ == "__main__":
    asyncio.run(main())