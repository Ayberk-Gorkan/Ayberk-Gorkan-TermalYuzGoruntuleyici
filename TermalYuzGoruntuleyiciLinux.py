import csv
import ctypes
import os
import re
import sys
import time
from ctypes import wintypes
import cv2
import numpy as np
import openpyxl

# --- DOSYA YOLLARI --
# Kaynak dosyalar bu betikle birlikte scripts/ klasöründe bulunuyor.
script_klasoru = os.path.dirname(os.path.abspath(__file__))
excel_path = os.path.join(script_klasoru, "annotated_calculation21EYLUL26.xlsx")
ana_klasor = os.path.join(script_klasoru, "frames_annotated")
meta_csv_path = os.path.join(script_klasoru, "faces_meta.csv")

WINDOW_NAME = "Etiketleme"
MAX_ADAY = 5  # ekranda gösterilecek en fazla aday sayısı (skor sütunu için)

# Doldurulacak sütunlar: (excel sütun indeksi, tip, ekranda gösterilecek isim)
# tip: "binary" -> 1/0/space   |  "score" -> CSV'den aday listesi + manuel giriş
SUTUNLAR = [
    (3, "binary", "Gercek Yuz: ON (front_real)"),
    (4, "binary", "Gercek Yuz: ARKA (back_real)"),
    (5, "binary", "Gercek Yuz: SAG (right_side_real)"),
    (6, "binary", "Gercek Yuz: SOL (left_side_real)"),
    (7, "score", "Skor (score - G)"),
    (8, "binary", "AI Tespiti: ON (front)"),
    (9, "binary", "AI Tespiti: ARKA (back)"),
    (10, "binary", "AI Tespiti: SAG (right_side)"),
    (11, "binary", "AI Tespiti: SOL (left_side)"),
    (12, "binary", "Tespit Dogru mu? (is_detected - L)"),
]
GORUNUS_BUTONLARI = [
    (3, "Gercek On"),
    (4, "Gercek Arka"),
    (5, "Gercek Sag"),
    (6, "Gercek Sol"),
    (8, "AI On"),
    (9, "AI Arka"),
    (10, "AI Sag"),
    (11, "AI Sol"),
]


def meta_csv_yukle(path, sessiz=False):
    """faces_meta.csv'den dosya adı -> [(detector, score), ...] sözlüğü döner."""
    lookup = {}
    if not os.path.exists(path):
        if not sessiz:
            print(f"[!] Uyarı: {path} bulunamadı. Skor önerisi yapılamayacak, manuel gireceksin.")
        return lookup

    try:
        with open(path, newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            alanlar = reader.fieldnames or []
            detector_sutunu = next(
                (
                    alan
                    for alan in alanlar
                    if alan and alan.strip().lower() in ("detector", "detectors")
                ),
                None,
            )
            if detector_sutunu is None:
                detector_sutunu = next(
                    (alan for alan in alanlar if not alan or not alan.strip()), None
                )
            if detector_sutunu is None:
                if not sessiz:
                    print("[!] Uyarı: faces_meta.csv içinde algılayıcı sütunu bulunamadı.")
                return lookup

            for row in reader:
                file_col = (row.get("file") or "").strip()
                detector = (row.get(detector_sutunu) or "").strip()
                score_str = (row.get("score") or "").strip()
                if not file_col or not detector:
                    continue
                try:
                    score_val = float(score_str)
                except ValueError:
                    continue
                if score_val.is_integer() and 100 <= score_val <= 999:
                    score_val /= 1000
                normalized_path = file_col.replace("\\", "/")
                base = os.path.splitext(os.path.basename(normalized_path))[0]
                lookup.setdefault(base, []).append((detector, score_val))
    except Exception as e:
        if not sessiz:
            print(f"[!] faces_meta.csv okunurken hata: {e}")

    return lookup


def skor_adaylarini_bul(lookup, dosya_adi):
    """Excel'deki dosya adını CSV'deki 'file' isimlendirmesine çevirip adayları bulur."""
    core_id = os.path.splitext(dosya_adi)[0]
    csv_key = core_id.replace("_", ".")
    adaylar = lookup.get(csv_key, [])
    return sorted(adaylar, key=lambda x: -x[1])

print("=== TERMAL ÇOKLU SÜTUN ETİKETLEME ARACI (Klavye Tabanlı, Stabil) ===")
print("Sütunlar sabit: C,D,E,F,G,H,I,J,K,L (10 sütun) - ayrıca sütun numarası sorulmaz.\n")

meta_lookup = meta_csv_yukle(meta_csv_path)
print(f"faces_meta.csv yüklendi: {len(meta_lookup)} benzersiz dosya eşleşmesi bulundu.\n")

alt_klasor_adi = input(
    "Taranacak alt klasörün adını girin (Örn: 001904): "
).strip()

while True:
    try:
        baslangic_satiri = int(
            input("Kaçıncı satırdan başlansın? (Örn: 2): ").strip()
        )
        break
    except ValueError:
        print("Geçersiz sayı, tekrar deneyin.")

while True:
    hedef_klasor = os.path.join(ana_klasor, alt_klasor_adi)
    if os.path.exists(hedef_klasor):
        break
    print(f"Hata: '{hedef_klasor}' adında bir klasör bulunamadı! Tekrar deneyin.")
    alt_klasor_adi = input(
        "Taranacak alt klasörün adını girin (Örn: 001904): "
    ).strip()


def natural_sort_key(s):
    return [
        int(text) if text.isdigit() else text.lower()
        for text in re.split(r"(\d+)", s)
    ]


def ekran_calisma_alani():
    if not hasattr(ctypes, "windll"):
        return 0, 0, 1280, 800

    alan = wintypes.RECT()
    ctypes.windll.user32.SystemParametersInfoW(
        0x0030, 0, ctypes.byref(alan), 0
    )
    return alan.left, alan.top, alan.right - alan.left, alan.bottom - alan.top


def goruntu_yukle(path):
    for deneme in range(3):
        try:
            img = cv2.imread(path, cv2.IMREAD_UNCHANGED)
            if img is None:
                veri = np.fromfile(path, dtype=np.uint8)
                if veri.size:
                    img = cv2.imdecode(veri, cv2.IMREAD_UNCHANGED)
            if img is not None:
                return img
        except (OSError, cv2.error):
            pass
        if deneme < 2:
            time.sleep(0.2)
    return None


try:
    wb = openpyxl.load_workbook(excel_path)
except FileNotFoundError:
    print(f"Hata: Excel dosyası bulunamadı: {excel_path}")
    sys.exit(1)

ws = wb.active

print(f"\n'{alt_klasor_adi}' klasörü taramaya hazır!")
print("Binary sütunlar: [1] Var | [0] Yok | [Space] Boş Bırak")
print("Skor sütunu (G): [1-5] Aday seç | [m] En yüksek | [t] Manuel yaz | [Space] Boş")
print("Genel: [b] Önceki sütun | [f] Sonraki sütun | [n] Sonraki fotoğraf | [p] Önceki fotoğraf | [q] Çıkış\n")

dosya_listesi = os.listdir(hedef_klasor)
dosya_listesi.sort(key=natural_sort_key)

# Tek, sabit pencere - hiçbir zaman yeniden yaratılmıyor
cv2.namedWindow(WINDOW_NAME, cv2.WINDOW_NORMAL)
mouse_button_rects = []
mouse_action = None
mouse_canvas_size = (1, 1)
pencere_boyutlandirildi = False
ekran_sol, ekran_ust, ekran_genislik, ekran_yukseklik = ekran_calisma_alani()
maks_goruntu_genislik = max(320, ekran_genislik - 40)
maks_goruntu_yukseklik = max(240, ekran_yukseklik - 100)
cv2.moveWindow(WINDOW_NAME, ekran_sol + 8, ekran_ust + 8)


def mouse_callback(event, x, y, _flags, _param):
    global mouse_action
    if event == cv2.EVENT_LBUTTONDOWN:
        canvas_genislik, canvas_yukseklik = mouse_canvas_size
        koordinatlar = [(x, y)]
        try:
            _, _, goruntu_genislik, goruntu_yukseklik = cv2.getWindowImageRect(WINDOW_NAME)
            if goruntu_genislik > 0 and goruntu_yukseklik > 0:
                koordinatlar.append((
                    int(x * canvas_genislik / goruntu_genislik),
                    int(y * canvas_yukseklik / goruntu_yukseklik),
                ))
        except cv2.error:
            pass
        for tiklama_x, tiklama_y in koordinatlar:
            for x1, y1, x2, y2, action in mouse_button_rects:
                if x1 <= tiklama_x <= x2 and y1 <= tiklama_y <= y2:
                    mouse_action = action
                    return


cv2.setMouseCallback(WINDOW_NAME, mouse_callback)


def guvenli_kaydet(wb_obj, path):
    while True:
        try:
            wb_obj.save(path)
            break
        except PermissionError:
            print(
                "\n[!] DİKKAT: Excel dosyası şu an açık! Lütfen kapatın, kapatınca"
                " kaydedeceğim..."
            )
            time.sleep(3)
        except Exception as e:
            print(f"\n[!] Excel kaydedilirken beklenmeyen hata: {e}")
            print("3 saniye sonra tekrar denenecek...")
            time.sleep(3)


def deger_metni(v):
    if v is None or v == "":
        return "-"
    return str(v)


def overlay_ciz(img, row, dosya_adi, sutun_idx, adaylar=None):
    """Sol kontrol panelini ve sagdaki fotografi tek goruntude birlestirir."""
    global mouse_button_rects, mouse_canvas_size
    canvas_w = maks_goruntu_genislik
    canvas_h = maks_goruntu_yukseklik
    canvas = np.full((canvas_h, canvas_w, 3), (22, 25, 24), dtype=np.uint8)
    panel_w = int(canvas_w * 0.32)
    padding = max(18, int(panel_w * 0.045))
    candidate_count = min(len(adaylar or []), MAX_ADAY)
    layout_scale = min(
        1.0, max(0.55, (canvas_h - 30) / (1000 + 25 * candidate_count))
    )
    mouse_canvas_size = (canvas_w, canvas_h)

    col_idx, tip, ekran_adi = SUTUNLAR[sutun_idx]
    mevcut = deger_metni(ws.cell(row=row, column=col_idx).value)
    if img.ndim == 2:
        photo = cv2.cvtColor(img, cv2.COLOR_GRAY2BGR)
    elif img.shape[2] == 4:
        photo = cv2.cvtColor(img, cv2.COLOR_BGRA2BGR)
    else:
        photo = img.copy()

    cv2.rectangle(canvas, (0, 0), (panel_w - 1, canvas_h - 1), (37, 42, 40), -1)
    cv2.line(canvas, (panel_w, 0), (panel_w, canvas_h), (90, 98, 94), 2)

    photo_x = panel_w + 24
    photo_y = 24
    photo_w = canvas_w - photo_x - 24
    photo_h = canvas_h - 48
    photo_scale = min(photo_w / photo.shape[1], photo_h / photo.shape[0])
    resized_w = max(1, int(photo.shape[1] * photo_scale))
    resized_h = max(1, int(photo.shape[0] * photo_scale))
    interpolation = cv2.INTER_AREA if photo_scale < 1 else cv2.INTER_CUBIC
    photo = cv2.resize(photo, (resized_w, resized_h), interpolation=interpolation)
    photo_x += (photo_w - resized_w) // 2
    photo_y += (photo_h - resized_h) // 2
    canvas[photo_y:photo_y + resized_h, photo_x:photo_x + resized_w] = photo

    text_x = padding
    max_text_w = panel_w - 2 * padding

    def panel_metni_yaz(metin, y, scale=0.48, color=(225, 230, 225)):
        scale = max(0.38, scale * layout_scale)
        words = str(metin).split()
        lines = []
        line = ""
        for word in words:
            candidate = f"{line} {word}".strip()
            text_w = cv2.getTextSize(
                candidate, cv2.FONT_HERSHEY_SIMPLEX, scale, 1
            )[0][0]
            if line and text_w > max_text_w:
                lines.append(line)
                line = word
            else:
                line = candidate
        if line:
            lines.append(line)

        for line in lines:
            while line and cv2.getTextSize(
                line, cv2.FONT_HERSHEY_SIMPLEX, scale, 1
            )[0][0] > max_text_w:
                line = line[:-1]
            cv2.putText(
                canvas, line, (text_x, y), cv2.FONT_HERSHEY_SIMPLEX,
                scale, color, 1, cv2.LINE_AA,
            )
            y += max(15, int(27 * layout_scale))
        return y + max(2, int(5 * layout_scale))

    y = int(44 * layout_scale)
    cv2.putText(
        canvas, "ETIKETLEME", (text_x, y), cv2.FONT_HERSHEY_SIMPLEX,
        max(0.58, 0.72 * layout_scale), (235, 240, 235), 2, cv2.LINE_AA,
    )
    y += int(28 * layout_scale)
    cv2.line(canvas, (text_x, y), (panel_w - padding, y), (90, 98, 94), 1)
    y += int(30 * layout_scale)
    y = panel_metni_yaz(f"Satir: {row}", y)
    y = panel_metni_yaz(f"Dosya: {dosya_adi}", y, 0.44)
    y = panel_metni_yaz(
        f"Sutun: {sutun_idx + 1}/{len(SUTUNLAR)}", y
    )
    y = panel_metni_yaz(ekran_adi, y, 0.52, (90, 225, 245))
    y = panel_metni_yaz(f"Mevcut deger: {mevcut}", y)
    skor_g = deger_metni(ws.cell(row=row, column=7).value)
    y = panel_metni_yaz(f"Skor (G): {skor_g}", y, 0.48, (100, 220, 120))
    y = panel_metni_yaz("Skor adaylari:", y, 0.48, (100, 220, 120))
    if adaylar:
        for i, (detector, score) in enumerate(adaylar[:MAX_ADAY]):
            detector_kisa = detector if len(detector) <= 36 else detector[:33] + "..."
            y = panel_metni_yaz(
                f"{i + 1}. {score:.4f} | {detector_kisa}", y, 0.43,
                (100, 220, 120),
            )
    else:
        y = panel_metni_yaz("CSV eslesmesi bulunamadi", y, 0.43, (80, 80, 240))
    y += int(8 * layout_scale)

    mouse_button_rects = []

    def buton_satiri_yaz(butonlar):
        nonlocal y
        button_h = max(24, int(44 * layout_scale))
        gap = max(4, int(10 * layout_scale))
        button_w = (panel_w - 2 * padding - gap * (len(butonlar) - 1)) // len(butonlar)
        for index, (label, action) in enumerate(butonlar):
            x1 = text_x + index * (button_w + gap)
            x2 = x1 + button_w
            y1, y2 = y, y + button_h
            fill = {
                "set_zero": (70, 75, 155),
                "set_one": (60, 120, 75),
                "manual_score": (135, 100, 45),
            }.get(action, (65, 75, 68))
            if action.startswith("toggle_binary_"):
                fill = (60, 120, 75) if label.endswith("1") else (70, 75, 75)
            cv2.rectangle(canvas, (x1, y1), (x2, y2), fill, -1)
            cv2.rectangle(canvas, (x1, y1), (x2, y2), (145, 155, 148), 1)
            font_scale = min(0.5, max(0.38, button_w / 180))
            label_w, label_h = cv2.getTextSize(
                label, cv2.FONT_HERSHEY_SIMPLEX, font_scale, 1
            )[0]
            label_x = x1 + (button_w - label_w) // 2
            label_y = y1 + (button_h + label_h) // 2
            cv2.putText(
                canvas, label, (label_x, label_y), cv2.FONT_HERSHEY_SIMPLEX,
                font_scale, (255, 255, 255), 1, cv2.LINE_AA,
            )
            mouse_button_rects.append((x1, y1, x2, y2, action))
        y += button_h + max(3, int(9 * layout_scale))

    y = panel_metni_yaz("Gercek yuz:", y, 0.45, (135, 205, 175))
    for index in range(0, 4, 2):
        buttons = []
        for col_idx, label in GORUNUS_BUTONLARI[index:index + 2]:
            value = ws.cell(row=row, column=col_idx).value
            value = str(value) if value in (0, 1) else "-"
            buttons.append((f"{label}: {value}", f"toggle_binary_{col_idx}"))
        buton_satiri_yaz(buttons)
    y += int(8 * layout_scale)
    y = panel_metni_yaz("AI tespiti:", y, 0.45, (135, 205, 175))
    for index in range(4, 8, 2):
        buttons = []
        for col_idx, label in GORUNUS_BUTONLARI[index:index + 2]:
            value = ws.cell(row=row, column=col_idx).value
            value = str(value) if value in (0, 1) else "-"
            buttons.append((f"{label}: {value}", f"toggle_binary_{col_idx}"))
        buton_satiri_yaz(buttons)
    buton_satiri_yaz([
        ("Skor bolumu", "score_field"),
        ("Skor gir", "manual_score"),
    ])
    detected_value = ws.cell(row=row, column=12).value
    detected_value = str(detected_value) if detected_value in (0, 1) else "Bos"
    buton_satiri_yaz([
        (f"Tespit dogru mu? (L): {detected_value}", "cycle_detection")
    ])
    buton_satiri_yaz([("Deger <", "previous_field"), ("Deger >", "next_field")])
    buton_satiri_yaz([("Foto <", "previous_photo"), ("Foto >", "next_photo")])
    buton_satiri_yaz([("Bos foto", "blank_photo"), ("Cikis", "quit")])
    if tip == "score":
        y = panel_metni_yaz("Klavye: 1-5 sec, m=max, t=deger gir", y, 0.40)

    return canvas


def skor_degeri_al():
    pencere_adi = "Skor gir"
    girdi = ""
    hata = ""
    cv2.namedWindow(pencere_adi, cv2.WINDOW_AUTOSIZE)
    try:
        while True:
            canvas = np.full((150, 520, 3), (22, 25, 24), dtype=np.uint8)
            cv2.putText(
                canvas, "Skor degerini girin:", (20, 42),
                cv2.FONT_HERSHEY_SIMPLEX, 0.7, (235, 240, 235), 1, cv2.LINE_AA,
            )
            cv2.putText(
                canvas, girdi or "_", (20, 88),
                cv2.FONT_HERSHEY_SIMPLEX, 0.8, (100, 220, 120), 1, cv2.LINE_AA,
            )
            if hata:
                cv2.putText(
                    canvas, hata, (20, 128),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.5, (80, 80, 240), 1, cv2.LINE_AA,
                )
            cv2.imshow(pencere_adi, canvas)
            key = cv2.waitKey(30) & 0xFF

            if key == 27:
                return False, None
            if key in (10, 13):
                if not girdi.strip():
                    return True, None
                try:
                    return True, float(girdi.strip().replace(",", "."))
                except ValueError:
                    hata = "Gecerli bir sayi girin."
            elif key in (8, 127):
                girdi = girdi[:-1]
                hata = ""
            elif (
                key in (ord("+"), ord("-"), ord("."), ord(","))
                or ord("0") <= key <= ord("9")
            ):
                girdi += chr(key)
                hata = ""
    finally:
        cv2.destroyWindow(pencere_adi)


def satiri_isle(row):
    global mouse_action, pencere_boyutlandirildi
    hucre_degeri = ws.cell(row=row, column=2).value
    if not hucre_degeri:
        return "skip"

    dosya_adi = os.path.basename(str(hucre_degeri).strip())
    if not dosya_adi:
        return "skip"

    desteklenen_uzantilar = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")
    dosya_adi_kucuk = dosya_adi.lower()
    if not dosya_adi_kucuk.endswith(desteklenen_uzantilar):
        dosya_adi += ".png"

    adaylar = []
    file_path = os.path.join(hedef_klasor, dosya_adi)
    if os.path.exists(file_path):
        adaylar.append(file_path)

    baslik = os.path.splitext(dosya_adi)[0].lower()
    for f in dosya_listesi:
        f_lower = f.lower()
        if not f_lower.endswith(desteklenen_uzantilar):
            continue
        if str(hucre_degeri).strip().lower() in f_lower or baslik in f_lower:
            adaylar.append(os.path.join(hedef_klasor, f))

    # Aynı dosyayı tekrar eklememek için
    adaylar = list(dict.fromkeys(adaylar))

    if not adaylar:
        return "skip"

    img = None
    for aday in adaylar:
        try:
            img = goruntu_yukle(aday)
            if img is not None:
                file_path = aday
                dosya_adi = os.path.basename(aday)
                break
        except Exception as e:
            print(f"[!] Görüntü okunurken hata ({aday}): {e}")

    if img is None:
        print(f"[!] Görüntü yüklenemedi (bozuk/desteklenmeyen dosya): {file_path}")
        return "skip"

    skor_lookup = meta_csv_yukle(meta_csv_path, sessiz=True)
    skor_adaylari = skor_adaylarini_bul(skor_lookup, dosya_adi)
    skor_hucresi = ws.cell(row=row, column=7)
    if skor_adaylari:
        skor_hucresi.value = skor_adaylari[0][1]

    sutun_idx = 0
    while sutun_idx < len(SUTUNLAR):
        col_idx, tip, _ = SUTUNLAR[sutun_idx]
        canvas = overlay_ciz(img, row, dosya_adi, sutun_idx, adaylar=skor_adaylari)
        if not pencere_boyutlandirildi:
            cv2.resizeWindow(WINDOW_NAME, canvas.shape[1], canvas.shape[0])
            pencere_boyutlandirildi = True
        cv2.imshow(WINDOW_NAME, canvas)
        # Bazı OpenCV sürümlerinde setWindowTitle bulunmaz; bu durum
        # etiketleme döngüsünü sonlandırmamalıdır.
        if hasattr(cv2, "setWindowTitle"):
            try:
                cv2.setWindowTitle(
                    WINDOW_NAME,
                    f"Etiketleme - Klasor: {alt_klasor_adi} | Satir: {row}",
                )
            except cv2.error:
                pass

        key = cv2.waitKey(30) & 0xFF
        action = None
        if mouse_action is not None:
            action = mouse_action
            mouse_action = None
        elif key != 0xFF:
            action = {
                ord("q"): "quit",
                ord("n"): "next_photo",
                ord("p"): "previous_photo",
                ord("b"): "previous_field",
                ord("f"): "next_field",
                ord("e"): "blank_photo",
            }.get(key)

        if action == "set_zero":
            key = ord("0")
        elif action == "set_one":
            key = ord("1")
        elif action == "manual_score":
            giris_tamam, skor_degeri = skor_degeri_al()
            if giris_tamam:
                ws.cell(row=row, column=7, value=skor_degeri)
            continue
        elif action == "score_field":
            sutun_idx = next(
                index
                for index, (_, field_type, _) in enumerate(SUTUNLAR)
                if field_type == "score"
            )
            continue
        elif action == "cycle_detection":
            cell = ws.cell(row=row, column=12)
            if cell.value == 1:
                cell.value = 0
            elif cell.value == 0:
                cell.value = None
            else:
                cell.value = 1
            continue
        elif action and action.startswith("toggle_binary_"):
            target_col = int(action.rsplit("_", 1)[1])
            cell = ws.cell(row=row, column=target_col)
            cell.value = 0 if cell.value == 1 else 1
            continue

        if action == "blank_photo":
            ws.cell(row=row, column=SUTUNLAR[-1][0], value=None)
            return "next"
        elif action == "quit":
            return "quit"
        elif action == "next_photo":
            return "next"
        elif action == "previous_photo":
            return "previous"
        elif action == "previous_field":
            sutun_idx = max(0, sutun_idx - 1)
            continue
        elif action == "next_field":
            sutun_idx = min(len(SUTUNLAR) - 1, sutun_idx + 1)
            continue

        if key != 0xFF and tip == "binary":
            if key == ord("1"):
                ws.cell(row=row, column=col_idx, value=1)
                sutun_idx += 1
            elif key == ord("0"):
                ws.cell(row=row, column=col_idx, value=0)
                sutun_idx += 1
            elif key == ord(" "):
                ws.cell(row=row, column=col_idx, value=None)
                sutun_idx += 1
            # Tanınmayan tuş: hiçbir şey yapma, aynı sütunda kal

        elif key != 0xFF:  # tip == "score"
            if key == ord(" "):
                ws.cell(row=row, column=col_idx, value=None)
                sutun_idx += 1
            elif key == ord("m") and skor_adaylari:
                ws.cell(row=row, column=col_idx, value=skor_adaylari[0][1])
                sutun_idx += 1
            elif key == ord("t"):
                giris_tamam, skor_degeri = skor_degeri_al()
                if giris_tamam:
                    ws.cell(row=row, column=col_idx, value=skor_degeri)
                    sutun_idx += 1
            elif ord("1") <= key <= ord("5"):
                secim = key - ord("1")
                if secim < len(skor_adaylari):
                    ws.cell(row=row, column=col_idx, value=skor_adaylari[secim][1])
                    sutun_idx += 1
                # aday yoksa: tanınmayan tuş gibi davran, aynı adımda kal
            # Tanınmayan tuş: hiçbir şey yapma, aynı sütunda kal

    return "ok"


try:
    row = baslangic_satiri
    while row <= ws.max_row:
        try:
            sonuc = satiri_isle(row)
        except KeyboardInterrupt:
            raise
        except Exception as e:
            print(f"[!] Satır {row} işlenirken beklenmeyen hata: {e}")
            print("Bu satır atlanıp devam ediliyor...")
            row += 1
            continue

        if sonuc == "quit":
            print("\nEtiketleme durduruldu, veriler kaydediliyor...")
            break
        elif sonuc == "next":
            guvenli_kaydet(wb, excel_path)
            row += 1
            continue
        elif sonuc == "previous":
            guvenli_kaydet(wb, excel_path)
            row = max(2, row - 1)
            continue
        elif sonuc == "skip":
            row += 1
            continue

        guvenli_kaydet(wb, excel_path)
        print(f"Satır {row} başarıyla güncellendi ve Excel'e kaydedildi.")
        row += 1

    else:
        print("Tarama tamamlandı!")

except KeyboardInterrupt:
    print("\n\n[Ctrl+C] Kullanıcı tarafından durduruldu. Kaydediliyor...")

finally:
    guvenli_kaydet(wb, excel_path)
    cv2.destroyAllWindows()
    print("Çıkış yapıldı, veriler güvende.")
