"""Model dosyasının içindeki ağırlıkları (float sayıları) göster"""
import struct, os, glob
# Ollama blob klasörü
blob_dir = os.path.expanduser("~/.ollama/models/blobs")
# En büyük dosyayı bul (o model ağırlıkları)
blobs = glob.glob(os.path.join(blob_dir, "sha256-*"))
if not blobs:
    print("Blob dosyası bulunamadı!")
    exit()

biggest = max(blobs, key=os.path.getsize)
size_gb = os.path.getsize(biggest) / (1024**3)
print(f"Model dosyası: {os.path.basename(biggest)}")
print(f"Boyut: {size_gb:.2f} GB")
print()
# Dosyayı aç ve ortalardan bir yerden float'ları oku
with open(biggest, "rb") as f:
    # GGUF header'ı atla, modelin ortasına git
    offset = os.path.getsize(biggest) // 2  # dosyanın ortası
    f.seek(offset)
    
    raw = f.read(200)  # 200 byte oku = 50 float32
    
    # float32 olarak yorumla (4 byte = 1 float)
    floats = struct.unpack(f"<{len(raw)//4}f", raw[:len(raw)//4*4])
    
    print(f"Offset: {offset:,} byte (dosyanın ortası)")
    print(f"Okunan: {len(floats)} adet float32 sayı")
    print()
    print("İşte modelin beynindeki sayılar:")
    print("=" * 60)
    for i, val in enumerate(floats):
        print(f"  ağırlık[{i:3d}] = {val:+.8f}")
    print("=" * 60)
    print()
    print(f"Toplam model: ~{size_gb * 1024**3 / 4 / 1e9:.1f} milyar böyle sayı")
    print("Her biri eğitim sırasında trilyonlarca metin okuyarak ayarlandı.")

