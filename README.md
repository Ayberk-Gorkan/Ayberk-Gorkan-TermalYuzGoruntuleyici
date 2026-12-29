# Ayberk-Gorkan-TermalYuzGoruntuleyici
Annotation tool for reviewing face detections in thermal images (M.Sc. thesis, Ostim Technical University)

# Termal Yüz Görüntüleyici

A keyboard-driven annotation tool for reviewing face detections in thermal images. It opens the images listed in an Excel workbook one by one, shows the box and the score of the detector, and writes the decisions of the annotator back to the same row.

The tool was written for the M.Sc. thesis *Face Detection in Thermal Images: A Comparative Study of YOLO26 and YuNet+MediaPipe Face Detection* (Ayberk Görkan, Ostim Technical University, 2026). This repository contains the annotation tool only. It does not contain the detectors, the analysis code or any data. The interface is in Turkish.

[Türkçe açıklama aşağıda.](#türkçe)

## Data and privacy

The images used in the thesis are clinical images of patients and **are not shared**. To use the tool, provide your own images and workbook. Thermal images of faces and their labels can be sensitive: do not commit them to a repository.

## Files

| File | Platform | Saves the workbook |
|---|---|---|
| `TermalYuzGoruntuleyiciWindows.py` | Windows 10/11 | When you quit with `q` or `Ctrl+C` |
| `TermalYuzGoruntuleyiciLinux.py` | Linux | After every image |

## Installation

Python 3 is required.

```
python -m pip install numpy opencv-python openpyxl
```

The Windows version also uses `tkinter`, which is included in the standard Python installer.

## Input

| Input | Content |
|---|---|
| Excel workbook (`.xlsx`) | One image per row, first row is the header, image name in column B |
| `frames_annotated/<subject>/` | Images with the detector box already drawn (PNG, JPG, BMP, TIFF or WebP) |
| `faces_meta.csv` (optional) | Detector scores, with the columns `file`, `detectors` and `score` |
| `detections_raw.xlsx` (optional, Windows only) | Raw scores; their mean is used if an image is not in `faces_meta.csv` |

**Windows:** set the four paths at the top of the script (`excel_path`, `ana_klasor`, `meta_csv_path`, `detections_raw_path`).

**Linux:** put the workbook, `frames_annotated` and `faces_meta.csv` in the same folder as the script. The name of the workbook is set in `excel_path`.

## Usage

Make a backup of the workbook and close it in Excel. Then run:

```
python TermalYuzGoruntuleyiciWindows.py
```

or, on Linux:

```
python3 TermalYuzGoruntuleyiciLinux.py
```

The program asks for the name of the subject folder (for example `001904`) and for the row to start from (`2` is the first row after the header).

### Columns

| Excel column | Meaning | Values |
|---|---|---|
| C, D, E, F | Visible face: front, back, right, left | `1`, `0` or empty |
| G | Score of the detector | Number |
| H, I, J, K | View of the detected face: front, back, right, left | `1`, `0` or empty |
| L | Is the detection correct? | `1`, `0` or empty |

If a score is found for an image, column G is filled automatically with the highest one when the image is opened, and an existing value is overwritten.

### Keys

| Key | Action |
|---|---|
| `1` / `0` / `Space` | Yes / no / empty, then go to the next field |
| `f` / `b` | Next / previous field |
| `n` / `p` | Next / previous image |
| `1`–`5` | In the score field: choose one of the listed scores |
| `m` | In the score field: choose the highest score |
| `t` | In the score field: type a score |
| `e` | Clear column L and go to the next image |
| `q` | Save and quit |

The buttons in the left panel do the same with the mouse. If the workbook is open in Excel while the program saves, the program waits until it is closed.

## Türkçe

Excel çalışma kitabındaki satırları termal görüntülerle eşleştirip yüz tespitlerini gözden geçirmeye yarayan, klavyeyle kullanılan bir etiketleme aracıdır. Her görüntü için yüzün görünüp görünmediği, yönü, dedektörün skoru ve tespitin doğru olup olmadığı aynı satıra yazılır.

- **Veriler paylaşılmamaktadır.** Tezde kullanılan görüntüler hasta görüntüleridir. Aracı kendi verinizle kullanabilirsiniz.
- **Kurulum:** `python -m pip install numpy opencv-python openpyxl`
- **Windows:** Betiğin başındaki dört yolu kendi dosyalarınıza göre düzenleyin, sonra `python TermalYuzGoruntuleyiciWindows.py` komutunu çalıştırın. Kayıt, `q` ile çıkınca yapılır.
- **Linux:** Çalışma kitabını, `frames_annotated` klasörünü ve `faces_meta.csv` dosyasını betikle aynı klasöre koyun, sonra `python3 TermalYuzGoruntuleyiciLinux.py` komutunu çalıştırın. Kayıt her görüntüden sonra yapılır.
- Başlamadan önce çalışma kitabını yedekleyin ve Excel'de kapatın.

Sütunlar ve tuşlar için yukarıdaki tablolara bakın.
