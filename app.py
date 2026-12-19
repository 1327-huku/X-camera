import os
import zipfile
import re
import datetime
import tempfile
import shutil
import io
import unicodedata
from flask import Flask, request, send_file, render_template_string
import openpyxl
import exifread
# from PIL import Image # Optional for CR3 fallback if needed, but exifr/JS handles client side

app = Flask(__name__)
# Allow large payloads (up to 50MB) just in case, though the client will only send JSON metadata
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024 

# --- UI Template (Simple & Clear) ---
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="ja">
<head>
    <meta charset="UTF-8">
    <title>📸 写真データ自動記録（ブラウザ解析版）</title>
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <script src="https://cdn.jsdelivr.net/npm/exifr/dist/full.umd.js"></script>
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 0; padding: 20px; background: #f0f2f5; color: #333; }
        .container { background: white; padding: 30px; border-radius: 12px; max-width: 600px; margin: 40px auto; box-shadow: 0 4px 12px rgba(0,0,0,0.05); }
        h1 { font-size: 1.4rem; margin-top: 0; text-align: center; color: #1a1a1a; }
        .description { font-size: 0.95rem; color: #666; margin-bottom: 25px; text-align: center; }
        .notice { font-size: 0.85rem; color: #0066cc; background: #e6f2ff; padding: 10px; border-radius: 6px; margin-bottom: 20px; text-align: center; }
        .form-group { margin-bottom: 20px; padding: 15px; background: #f8f9fa; border-radius: 8px; border: 1px solid #e9ecef; }
        label { display: block; margin-bottom: 8px; font-weight: 600; font-size: 0.95rem; }
        input[type="file"] { width: 100%; }
        button { width: 100%; background: #0070f3; color: white; border: none; padding: 14px; font-size: 1rem; font-weight: bold; border-radius: 8px; cursor: pointer; transition: background 0.2s; margin-top: 10px; }
        button:hover { background: #005bb5; }
        button:disabled { background: #ccc; cursor: not-allowed; }
        #status { margin-top: 15px; text-align: center; font-size: 0.9rem; font-weight: bold; color: #d32f2f; }
        .footer { text-align: center; margin-top: 20px; font-size: 0.8rem; color: #999; }
    </style>
</head>
<body>
    <div class="container">
        <h1>📸 写真データ自動記録</h1>
        <p class="description">写真を選択すると、端末内でメタデータを解析し、<br>自動入力されたExcelファイルがダウンロードされます。</p>
        
        <div class="notice">
            🔒 <strong>安全＆高速処理</strong><br>
            画像自体はサーバーに送信・保存されません。<br>（解析完了後、文字データだけを送信して即破棄されます）
        </div>

        <div class="form-group">
            <label>写真データを選択（最大2枚）</label>
            <input type="file" id="photoInput" accept="image/*,.cr2,.cr3,.arw,.nef,.dng" multiple>
        </div>
        
        <button id="processBtn" disabled>写真を解析してダウンロード</button>
        <div id="status"></div>
    </div>
    <div class="footer">Powered by Vercel & Flask</div>

    <script>
        const fileInput = document.getElementById('photoInput');
        const processBtn = document.getElementById('processBtn');
        const statusDiv = document.getElementById('status');

        fileInput.addEventListener('change', () => {
            if (fileInput.files.length > 0) {
                if (fileInput.files.length > 2) {
                    statusDiv.textContent = "※写真は最大2枚まで選択してください。";
                    processBtn.disabled = true;
                } else {
                    statusDiv.textContent = "";
                    processBtn.disabled = false;
                }
            } else {
                processBtn.disabled = true;
            }
        });

        processBtn.addEventListener('click', async () => {
            const files = fileInput.files;
            if (files.length === 0 || files.length > 2) return;

            processBtn.disabled = true;
            statusDiv.style.color = "#333";
            statusDiv.textContent = "画像を解析中...";

            let extractedData = [];

            try {
                for (let i = 0; i < files.length; i++) {
                    const file = files[i];
                    // exifrを使ってブラウザ側でメタデータを抽出 (CR3にも一部対応、JPEG/TIFF系は完全対応)
                    const exif = await exifr.parse(file, {tiff: true, exif: true});
                    
                    if (!exif || Object.keys(exif).length === 0) {
                        throw new Error(`「${file.name}」にはメタデータがありません。（スクリーンショットなどの可能性があります）`);
                    }

                    // 必要なデータだけを抽出してJSON化
                    extractedData.push({
                        FileName: file.name,
                        DateTimeOriginal: exif.DateTimeOriginal ? exif.DateTimeOriginal.toISOString() : null,
                        Make: exif.Make,
                        Model: exif.Model,
                        LensModel: exif.LensModel,
                        ExposureProgram: exif.ExposureProgram,
                        FocalLength: exif.FocalLength,
                        FNumber: exif.FNumber,
                        ExposureTime: exif.ExposureTime,
                        ISO: exif.ISO,
                        ExposureCompensation: exif.ExposureCompensation,
                        WhiteBalance: exif.WhiteBalance
                    });
                }
            } catch (error) {
                statusDiv.style.color = "#d32f2f";
                statusDiv.textContent = "エラー: " + error.message;
                processBtn.disabled = false;
                return;
            }

            if (extractedData.length === 0) {
                statusDiv.style.color = "#d32f2f";
                statusDiv.textContent = "有効なメタデータが見つかりませんでした。";
                processBtn.disabled = false;
                return;
            }

            statusDiv.textContent = "Excelを生成中...";

            // 抽出したテキストデータだけをサーバーに送信
            try {
                const response = await fetch('/process', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ photos: extractedData })
                });

                if (!response.ok) {
                    const errText = await response.text();
                    throw new Error(errText);
                }

                // Excelファイルをダウンロード
                const blob = await response.blob();
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                
                // Content-Dispositionからファイル名を取得
                let filename = "自動入力.xlsx";
                const disposition = response.headers.get('Content-Disposition');
                if (disposition && disposition.indexOf('filename=') !== -1) {
                    const matches = /filename[^;=\n]*=((['"]).*?\2|[^;\n]*)/.exec(disposition);
                    if (matches != null && matches[1]) {
                        filename = decodeURIComponent(matches[1].replace(/['"]/g, ''));
                    }
                }
                
                a.download = filename;
                document.body.appendChild(a);
                a.click();
                window.URL.revokeObjectURL(url);
                a.remove();

                statusDiv.style.color = "#2e7d32";
                statusDiv.textContent = "✅ ダウンロードが完了しました！";
            } catch (error) {
                statusDiv.style.color = "#d32f2f";
                statusDiv.textContent = "サーバーエラー: " + error.message;
            } finally {
                processBtn.disabled = false;
            }
        });
    </script>
</body>
</html>
'''

# --- XML Validation Restoration ---
def restore_excel_validations(orig_path, gen_path, target_sheet_name="データ票"):
    try:
        import xml.etree.ElementTree as ET
        sheet_xml_path = None
        
        # 1. ターゲットシートのXMLパスを特定
        with zipfile.ZipFile(orig_path, 'r') as z:
            wb_xml = z.read('xl/workbook.xml').decode('utf-8')
            m = re.search(f'<sheet [^>]*name="{target_sheet_name}"[^>]*r:id="([^"]+)"', wb_xml)
            if not m: return
            rid = m.group(1)
            
            rels_xml = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
            m2 = re.search(f'<Relationship [^>]*Id="{rid}"[^>]*Target="([^"]+)"', rels_xml)
            if not m2: return
            target_raw = m2.group(1)
            sheet_xml_path = "xl/" + target_raw.lstrip("/") if not target_raw.startswith("xl/") else target_raw
            
            orig_sheet_xml = z.read(sheet_xml_path).decode('utf-8')
            
        # 2. 原本XMLからプルダウン設定（dataValidations, extLst等）を抽出
        dv_match = re.search(r'<dataValidations[\s>].*?</dataValidations>', orig_sheet_xml, re.DOTALL)
        extlst_match = re.search(r'<extLst>.*?</extLst>', orig_sheet_xml, re.DOTALL)
        
        if not dv_match and not extlst_match:
            return 
            
        # 3. 新しいファイルへ注入（名前空間の保持にも配慮）
        temp_gen = str(gen_path) + ".tmp"
        with zipfile.ZipFile(gen_path, 'r') as zin, zipfile.ZipFile(temp_gen, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                content = zin.read(item.filename)
                if item.filename == sheet_xml_path:
                    gen_sheet_xml = content.decode('utf-8')
                    
                    # 既存の不完全なタグを削除
                    gen_sheet_xml = re.sub(r'<dataValidations[\s>].*?</dataValidations>', '', gen_sheet_xml, flags=re.DOTALL)
                    gen_sheet_xml = re.sub(r'<extLst>.*?</extLst>', '', gen_sheet_xml, flags=re.DOTALL)
                    
                    # 名前空間の追加（xm, x14等が欠けている場合への対策）
                    if 'xmlns:x14="' not in gen_sheet_xml:
                        gen_sheet_xml = gen_sheet_xml.replace('<worksheet ', '<worksheet xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ')
                    if 'xmlns:xm="' not in gen_sheet_xml:
                        gen_sheet_xml = gen_sheet_xml.replace('<worksheet ', '<worksheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" ')
                    
                    insert_str = ""
                    if dv_match: insert_str += dv_match.group(0)
                    if extlst_match: insert_str += extlst_match.group(0)
                    
                    gen_sheet_xml = gen_sheet_xml.replace('</worksheet>', f'{insert_str}</worksheet>')
                    content = gen_sheet_xml.encode('utf-8')
                zout.writestr(item, content)
        
        os.replace(temp_gen, gen_path)
    except Exception as e:
        print("Validation restore error:", e)

# --- Data Formatters ---
class DataFormatter:
    @staticmethod
    def format_f_number(f_val):
        if f_val is None: return None
        try:
            f_float = float(f_val)
            if f_float >= 10 and f_float.is_integer():
                return f"F {int(f_float)}"
            return f"F {f_float:.1f}" # .0を残す
        except:
            return str(f_val)

    @staticmethod
    def format_shutter_speed(ss_val):
        if ss_val is None: return None
        try:
            ss_float = float(ss_val)
            if ss_float < 1.0:
                return f"1/{int(round(1/ss_float))}"
            return str(ss_val)
        except:
            return str(ss_val)

    @staticmethod
    def format_exposure_mode(prog):
        if not prog: return None
        prog_str = str(prog).lower()
        if "aperture" in prog_str or "av" in prog_str: return "Av：絞り優先AE"
        if "shutter" in prog_str or "tv" in prog_str: return "Tv：シャッター優先AE"
        if "manual" in prog_str or "m" in prog_str: return "M：マニュアル"
        if "program" in prog_str or "p" in prog_str: return "P：プログラムAE"
        if "bulb" in prog_str: return "バルブ撮影"
        return "P：プログラムAE" # Fallback

    @staticmethod
    def format_exposure_comp(ec):
        if ec is None: return "±0"
        try:
            val = float(ec)
            if val == 0: return "±0"
            sign = "+" if val > 0 else "-"
            abs_val = abs(val)
            
            # 分数処理
            if abs_val in [0.333, 0.33, 0.34]: return f"{sign}1/3EV"
            if abs_val in [0.666, 0.66, 0.67]: return f"{sign}2/3EV"
            if abs_val == 1.0: return f"{sign}1EV"
            if abs_val in [1.333, 1.33, 1.34]: return f"{sign}1・1/3EV"
            if abs_val in [1.666, 1.66, 1.67]: return f"{sign}1・2/3EV"
            if abs_val == 2.0: return f"{sign}2EV"
            
            if abs_val.is_integer(): return f"{sign}{int(abs_val)}EV"
            return f"{sign}{abs_val:.1f}EV"
        except:
            return "±0"

    @staticmethod
    def format_white_balance(wb):
        if not wb: return "AWB（ﾎﾜｲﾄ優先）"
        wb_str = str(wb).lower()
        if "auto" in wb_str: return "AWB（ﾎﾜｲﾄ優先）"
        if "daylight" in wb_str or "sun" in wb_str: return "太陽光"
        if "shade" in wb_str: return "日陰"
        if "cloud" in wb_str: return "曇り"
        if "tungsten" in wb_str or "incandescent" in wb_str: return "白熱電球"
        if "fluorescent" in wb_str: return "蛍光灯"
        if "flash" in wb_str: return "ストロボ"
        return "AWB（ﾎﾜｲﾄ優先）"

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/process', methods=['POST'])
def process():
    data = request.json
    if not data or 'photos' not in data:
        return "メタデータが不足しています", 400
        
    photos = data['photos']
    if len(photos) > 2:
        photos = photos[:2]

    # GitHubリポジトリ内に配置されたテンプレートExcelファイルを指定
    TEMPLATE_EXCEL = "01.作品データ票（2026～）.xlsx"
    
    # 日本語ファイル名（濁点等）のNFC正規化チェックでファイルを探す
    found_template = None
    for fn in os.listdir('.'):
        if unicodedata.normalize('NFC', fn) == unicodedata.normalize('NFC', TEMPLATE_EXCEL):
            found_template = fn
            break
            
    if not found_template or not os.path.exists(found_template):
        return f"サーバーにテンプレートファイルが見つかりません: {TEMPLATE_EXCEL}", 500

    with tempfile.TemporaryDirectory() as temp_dir:
        new_excel_path = os.path.join(temp_dir, "output.xlsx")
        shutil.copy2(found_template, new_excel_path)
        
        try:
            wb = openpyxl.load_workbook(new_excel_path)
            ws = wb["データ票"]
        except Exception as e:
            return f"Excelファイルの読み込みエラー: {e}", 500
        
        BLOCK_SIZE = 20
        weekdays = ["月", "火", "水", "木", "金", "土", "日"]
        
        for idx, pdata in enumerate(photos):
            start_row = (idx * BLOCK_SIZE) + 1  
            
            # --- 動的データ（EXIF）の書き込み ---
            dto_str = pdata.get("DateTimeOriginal")
            if dto_str:
                try:
                    # ISO文字列 "2026-08-03T09:58:00.000Z" 等のパース
                    dt = datetime.datetime.fromisoformat(dto_str.replace('Z', '+00:00'))
                    ws.cell(start_row + 5, 4, value=dt.year)
                    ws.cell(start_row + 5, 9, value=dt.month)
                    ws.cell(start_row + 5, 12, value=dt.day)
                    ws.cell(start_row + 5, 16, value=weekdays[dt.weekday()])
                    ws.cell(start_row + 5, 20, value=dt.hour)
                    ws.cell(start_row + 5, 23, value=f"{dt.minute:02d}")
                except:
                    pass

            ws.cell(start_row + 7, 4, value=DataFormatter.format_exposure_mode(pdata.get("ExposureProgram")))
            
            fl_val = pdata.get("FocalLength")
            if fl_val:
                try: ws.cell(start_row + 7, 21, value=int(float(fl_val)))
                except: pass
                
            ws.cell(start_row + 8, 4, value=DataFormatter.format_f_number(pdata.get("FNumber")))
            ws.cell(start_row + 8, 21, value=DataFormatter.format_shutter_speed(pdata.get("ExposureTime")))
            
            iso_val = pdata.get("ISO")
            if iso_val:
                try: ws.cell(start_row + 9, 4, value=int(float(iso_val)))
                except: pass
                
            ws.cell(start_row + 9, 21, value=DataFormatter.format_exposure_comp(pdata.get("ExposureCompensation")))
            ws.cell(start_row + 10, 4, value=DataFormatter.format_white_balance(pdata.get("WhiteBalance")))

            # --- 固定値（絶対ルール）の書き込み ---
            ws.cell(start_row + 6, 4, value="EOS　R6　MK-Ⅱ")         # カメラ
            ws.cell(start_row + 6, 17, value="RF24-240mm F4-6.3 IS") # レンズ
            ws.cell(start_row + 11, 21, value="不使用（手持ち）")      # 三脚等
            ws.cell(start_row + 12, 4, value="なし")                   # その他撮影情報
            ws.cell(start_row + 12, 21, value="DPP")                   # 現像処理ソフト等
            ws.cell(start_row + 13, 4, value="他：XK150")              # プリンタ機種

        wb.save(new_excel_path)
        wb.close()
        
        # プルダウン（データ入力規則）の復元
        restore_excel_validations(found_template, new_excel_path, "データ票")
        
        out_filename = f"自動入力_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        # Flaskで日本語ファイル名付きでダウンロードさせるための対応
        from urllib.parse import quote
        response = send_file(new_excel_path, as_attachment=True)
        response.headers["Content-Disposition"] = f"attachment; filename*=UTF-8''{quote(out_filename)}"
        return response

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=8000)
