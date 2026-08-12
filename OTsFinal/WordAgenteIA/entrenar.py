from roboflow import Roboflow
from ultralytics import YOLO

# 1. Descarga tu dataset desde Roboflow
rf = Roboflow(api_key="FcXOAV60mhuytmkYfHee")
project = rf.workspace("pamelas-workspace-h0jhg").project("my-first-project-pyzgz")
version = project.version(1)
dataset = version.download("yolov11")


# 2. Carga el modelo base
model = YOLO("yolo11s.pt")

# 3. Entrena con tu dataset
results = model.train(
    data=f"{dataset.location}/data.yaml",
    epochs=30,        # más epochs = más preciso (pero tarda más)
    imgsz=640,
    device="cpu"      # usamos CPU
)

print("✅ Entrenamiento completo!")
print("📁 Modelo guardado en: runs/detect/train/weights/best.pt")

