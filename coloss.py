import os
import re
import uuid
import json
import requests
from pptx import Presentation
from pptx.util import Inches
from PIL import Image
from pathlib import Path
import comtypes.client
import os
import shutil

# === CONFIG (pre-filled)
FLASK_UPLOAD_URL = "https://updated-host-2.onrender.com/upload"
TOKEN = "d5856caabc4fe24e0aa22d9b155bfe34"
API_URL = "https://app.colossyan.com/api/v1/video-generation-jobs"
ACTOR_ASSET_ID = "anthony1_front"
SPEAKER_ID = "gUABw7pXQjhjt0kNFBTF"

VIDEO_SIZE = { "width": 1500, "height": 1125 }
TEMP_IMG_FOLDER = "slides_temp"

# === Extract speaker notes
def extract_notes_from_pptx(pptx_path):
    prs = Presentation(pptx_path)
    notes = []
    for slide in prs.slides:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes.append(slide.notes_slide.notes_text_frame.text.strip())
        else:
            notes.append(" ")
    return notes

def read_notes_from_file(path, expected_count):
    with open(path, 'r', encoding='utf-8') as f:
        content = f.read()
    slides = re.findall(r"Slide\s+\d+:\s*(.*?)(?=Slide\s+\d+:|\Z)", content, re.DOTALL | re.IGNORECASE)
    slides = [s.strip() for s in slides]
    return slides + [" "] * (expected_count - len(slides))

# === Convert slides to blank white images
def convert_pptx_to_images_via_powerpoint(pptx_path, output_folder):
    # Ensure absolute paths
    pptx_path = os.path.abspath(pptx_path)
    output_folder = os.path.abspath(output_folder)

    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
    powerpoint.Visible = 1

    deck = powerpoint.Presentations.Open(pptx_path)
    deck.SaveAs(output_folder, 17)  # 17 = ppSaveAsJPG
    image_folder = pptx_path.replace(".pptx", "").split("\\")[-1] + ".jpg"
    generated_folder = os.path.join(os.path.dirname(output_folder), image_folder)

    if os.path.exists(generated_folder):
        for img_file in os.listdir(generated_folder):
            if img_file.lower().endswith(".jpg"):
                shutil.move(os.path.join(generated_folder, img_file),
                        os.path.join(output_folder, img_file))
        shutil.rmtree(generated_folder)
    deck.Close()
    powerpoint.Quit()

    return len([f for f in os.listdir(output_folder) if f.endswith(".jpg")])


# === Upload images to your Flask server
def upload_images():
    urls = []
    for filename in sorted(os.listdir(TEMP_IMG_FOLDER)):
        if filename.lower().endswith(".jpg"):
            with open(os.path.join(TEMP_IMG_FOLDER, filename), 'rb') as f:
                res = requests.post(FLASK_UPLOAD_URL, files={'file': f})

                if res.ok:
                    urls.append(res.json()['image_url'])
                else:
                    print(f"❌ Upload failed for {filename}")
    return urls



def build_scenes(image_urls, speaker_notes):
    scenes = []

    for i, (img_url, text) in enumerate(zip(image_urls, speaker_notes)):
        actor_track_id = str(uuid.uuid4())
        actor_reference_id = str(uuid.uuid4())
        image_reference_id = str(uuid.uuid4())
        block_id = str(uuid.uuid4())
        blend_id = "97ab1312-60d7-4530-a92e-cfef45147a59"

        # ✅ Background image track
        tracks = [
            {
                "type": "image",
                "imageUrl": img_url,
                "referenceId": image_reference_id,
                "size": VIDEO_SIZE,
                "position": {"x": 0, "y": 0}
            },
            {
                "type": "actor",
                "trackId": actor_track_id,
                "referenceId": actor_reference_id,
                "actor": ACTOR_ASSET_ID,
                "variant": "shoulder",
                "view": "front",
                "quality": "studio",
                "position": {"x": 949, "y": 814},
                "size": {"width": 622, "height": 622},
                #"removeBackground": True,
                "crop": {"right": 0, "top": 0, "left": 0, "bottom": 0.5},
                "hasSubtitles": False,
                "animationTimingMode": "words",
                "sequentialBlendId": blend_id,
                "rotation": 0,
                "opaque": False
            }
        ]

        # ✅ Script block for voice-over
        script = [
            {
                "blockId": block_id,
                "actorTrackId": actor_track_id,
                "children": [{"text": text}],
                "voiceSettings": {
                    "pause": 0,
                    "similarityBoost": 0.75,
                    "stability": 0.5,
                    "style": 0,
                    "pitch": 1,
                    "speed": 1
                },
                "speakerId": SPEAKER_ID,
                "languageCode": "en",
                "type": "paragraph"
            }
        ]

        # ✅ Scene combining all tracks
        scenes.append({
            "tracks": tracks,
            "script": script,
            "intrinsicDurationTrackReference": actor_reference_id
              
        })

    return scenes


# === Trigger Colossyan API
def send_to_colossyan(scenes):
    payload = {
        "videoCreative": {
            "settings": {
                "name": "Auto Generated Video",
                "generationResolution": "1080p",
                "videogenBackend": "forge",
                "videoSize": VIDEO_SIZE
            },
            "scenes": scenes
        }
    }

    headers = {
        "Authorization": f"Bearer {TOKEN}",
        "Content-Type": "application/json"
    }

    response = requests.post(API_URL, headers=headers, json=payload)
    print("📬 Status:", response.status_code)
    try:
        res = response.json()
        if response.ok:
            print("✅ Video created successfully!")
            print("🎬 Video ID:", res.get("videoId"))
            print("🆔 Job ID:", res.get("id"))
        else:
            print("❌ Error:", json.dumps(res, indent=2))
    except Exception as e:
        print("⚠️ Failed to decode response:", str(e))

if os.path.exists(TEMP_IMG_FOLDER):
    for f in os.listdir(TEMP_IMG_FOLDER):
        os.remove(os.path.join(TEMP_IMG_FOLDER, f))
else:
    os.makedirs(TEMP_IMG_FOLDER)

# === Main CLI Logic
def main():
    print("📂 Welcome to Auto Video Creator")
    pptx_path = input("📎 Enter path to your PPTX file: ").strip()

    if not os.path.exists(pptx_path):
        print("❌ File does not exist.")
        return

    has_notes = input("📝 Does PPTX contain speaker notes? (y/n): ").strip().lower()

    slide_count = len(Presentation(pptx_path).slides)
    print(f"📊 Total slides: {slide_count}")

    if has_notes == "y":
        notes = extract_notes_from_pptx(pptx_path)
    else:
        notes_txt = input("📄 Enter path to speaker_notes.txt: ").strip()
        if not os.path.exists(notes_txt):
            print("❌ Notes file not found.")
            return
        notes = read_notes_from_file(notes_txt, slide_count)

    convert_pptx_to_images_via_powerpoint(pptx_path, TEMP_IMG_FOLDER)  # ✅ correct renderer

    print("📤 Uploading images to Flask server...")
    print(f"🧾 Notes Count: {len(notes)}")
    print(f"📸 Slide Images: {len(os.listdir(TEMP_IMG_FOLDER))}")
    print("🖼 Files:", os.listdir(TEMP_IMG_FOLDER))

    image_urls = upload_images()
    print("DEBUG: Uploaded image URLs:", image_urls)  # Add this line

    if len(image_urls) != len(notes):
        print("❌ Slide-image and note count mismatch!")
        return

    print("🎬 Building video scenes...")
    scenes = build_scenes(image_urls, notes)

    print("🚀 Sending to Colossyan...")
    send_to_colossyan(scenes)

if __name__ == "__main__":
    main()