"""
================================================================================
PROGRAM PREDIKASI CUACA JAKARTA 7 HARI
================================================================================
Fungsi: Mengambil data cuaca dari Open-Meteo API dan menyimpan ke Excel
Dibuat: 26 Juni 2026
Bahasa: Python 3
Library: requests, pandas, matplotlib, openpyxl, xlsxwriter
================================================================================
"""

# ============================================
# 1. IMPORT LIBRARY
# ============================================
import requests
import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime
import locale
import os
import sys

# Untuk Excel
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.drawing.image import Image as XLImage

# ============================================
# 2. SET LOKALISASI BAHASA INDONESIA
# ============================================
print("⏳ Mengatur lokalisasi Bahasa Indonesia...")

# Dictionary mapping hari dan bulan ke Bahasa Indonesia
HARI_INDONESIA = {
    'Monday': 'Senin', 'Tuesday': 'Selasa', 'Wednesday': 'Rabu', 
    'Thursday': 'Kamis', 'Friday': 'Jumat', 'Saturday': 'Sabtu', 
    'Sunday': 'Minggu'
}

BULAN_INDONESIA = {
    'January': 'Januari', 'February': 'Februari', 'March': 'Maret',
    'April': 'April', 'May': 'Mei', 'June': 'Juni',
    'July': 'Juli', 'August': 'Agustus', 'September': 'September',
    'October': 'Oktober', 'November': 'November', 'December': 'Desember'
}

def format_tanggal_indo(tanggal_obj):
    """Format tanggal ke Bahasa Indonesia"""
    hari = HARI_INDONESIA[tanggal_obj.strftime('%A')]
    tanggal = tanggal_obj.strftime('%d')
    bulan = BULAN_INDONESIA[tanggal_obj.strftime('%B')]
    tahun = tanggal_obj.strftime('%Y')
    return f"{hari}, {tanggal} {bulan} {tahun}"

def format_hari_indo(tanggal_obj):
    """Format hari saja ke Bahasa Indonesia"""
    return HARI_INDONESIA[tanggal_obj.strftime('%A')]

def format_bulan_indo(tanggal_obj):
    """Format bulan saja ke Bahasa Indonesia"""
    return BULAN_INDONESIA[tanggal_obj.strftime('%B')]

# Coba set locale ke Indonesia
try:
    locale.setlocale(locale.LC_TIME, 'id_ID.UTF-8')
    print("✅ Lokalisasi Indonesia berhasil diaktifkan")
except:
    try:
        locale.setlocale(locale.LC_TIME, 'Indonesian_Indonesia.1252')
        print("✅ Lokalisasi Indonesia berhasil diaktifkan (Windows)")
    except:
        print("⚠️ Lokalisasi tidak tersedia, menggunakan mapping manual")

# ============================================
# 3. AMBIL DATA CUACA DARI API
# ============================================
print("\n⏳ Mengambil data cuaca dari Open-Meteo API...")

# Koordinat Jakarta
LATITUDE = -6.21462
LONGITUDE = 106.84513

# URL API Open-Meteo
url = f"https://api.open-meteo.com/v1/forecast?latitude={LATITUDE}&longitude={LONGITUDE}&daily=temperature_2m_max,temperature_2m_min,weathercode,precipitation_sum,wind_speed_10m_max&timezone=Asia/Jakarta&forecast_days=7"

try:
    response = requests.get(url, timeout=30)
    response.raise_for_status()  # Cek error HTTP
    data = response.json()
    print("✅ Data berhasil diambil dari API")
except requests.exceptions.RequestException as e:
    print(f"❌ Error mengambil data: {e}")
    sys.exit(1)

# ============================================
# 4. OLAH DATA
# ============================================
print("⏳ Mengolah data...")

daily_data = data['daily']

# Mapping kode cuaca (dengan emoji)
weather_codes = {
    0: '☀️ Cerah', 
    1: '🌤️ Cerah Berawan', 
    2: '⛅ Berawan Sebagian',
    3: '☁️ Berawan', 
    45: '🌫️ Kabut', 
    51: '🌧️ Gerimis Ringan',
    53: '🌧️ Gerimis Sedang', 
    55: '🌧️ Gerimis Lebat',
    61: '🌧️ Hujan Ringan', 
    63: '🌧️ Hujan Sedang', 
    65: '🌧️ Hujan Lebat',
    80: '🌧️ Hujan Ringan', 
    81: '🌧️ Hujan Sedang', 
    82: '🌧️ Hujan Lebat',
    95: '⛈️ Badai Petir'
}

# Olah data dengan Bahasa Indonesia
weather_list = []
for i in range(len(daily_data['time'])):
    date_obj = datetime.strptime(daily_data['time'][i], '%Y-%m-%d')
    
    # Format tanggal dalam Bahasa Indonesia
    tanggal_formatted = format_tanggal_indo(date_obj)
    hari_formatted = format_hari_indo(date_obj)
    
    weather_list.append({
        'Tanggal': tanggal_formatted,
        'Hari': hari_formatted,
        'Suhu Max (°C)': round(daily_data['temperature_2m_max'][i], 1),
        'Suhu Min (°C)': round(daily_data['temperature_2m_min'][i], 1),
        'Rata-rata (°C)': round((daily_data['temperature_2m_max'][i] + daily_data['temperature_2m_min'][i]) / 2, 1),
        'Kondisi': weather_codes.get(daily_data['weathercode'][i], f'Kode {daily_data["weathercode"][i]}'),
        'Curah Hujan (mm)': round(daily_data['precipitation_sum'][i], 1),
        'Kecepatan Angin (km/jam)': round(daily_data['wind_speed_10m_max'][i], 1)
    })

df = pd.DataFrame(weather_list)

print("✅ Data berhasil diolah")
print(f"📊 Jumlah hari: {len(df)} hari")

# ============================================
# 5. TAMPILKAN DI CONSOLE (BAHASA INDONESIA)
# ============================================
print("\n" + "="*80)
print("🌤️  PRAKIRAAN CUACA JAKARTA 7 HARI KEDEPAN")
print("="*80)
print(f"📅 Diperbarui: {datetime.now().strftime('%d %B %Y %H:%M')} WIB")
print("="*80)

for idx, row in df.iterrows():
    print(f"\n📆 {row['Tanggal']}")
    print(f"   🌡️  {row['Suhu Min (°C)']:.1f}°C - {row['Suhu Max (°C)']:.1f}°C (Rata-rata: {row['Rata-rata (°C)']:.1f}°C)")
    print(f"   ☁️  {row['Kondisi']}")
    print(f"   💧 Hujan: {row['Curah Hujan (mm)']:.1f} mm")
    print(f"   💨 Angin: {row['Kecepatan Angin (km/jam)']:.0f} km/jam")

# Tambahkan rekomendasi
print("\n" + "-"*80)
print("💡 REKOMENDASI:")
for idx, row in df.iterrows():
    if row['Suhu Max (°C)'] > 32:
        print(f"   🔥 {row['Hari']}: Cuaca panas! Gunakan tabir surya dan minum air putih cukup.")
    elif row['Curah Hujan (mm)'] > 5:
        print(f"   🌧️ {row['Hari']}: Bawa payung! Potensi hujan tinggi.")
print("-"*80)

# ============================================
# 6. BUAT GRAFIK
# ============================================
print("\n⏳ Membuat grafik visualisasi...")

# Buat label sumbu x dengan format tanggal pendek (contoh: "26 Jun")
labels_x = []
for i in range(len(df)):
    date_obj = datetime.strptime(daily_data['time'][i], '%Y-%m-%d')
    label = f"{date_obj.strftime('%d')} {BULAN_INDONESIA[date_obj.strftime('%B')][:3]}"
    labels_x.append(label)

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(12, 10))

# Grafik 1: Suhu
ax1.plot(labels_x, df['Suhu Max (°C)'], marker='o', linewidth=3, 
         label='Suhu Maks', color='red', markersize=10)
ax1.plot(labels_x, df['Suhu Min (°C)'], marker='s', linewidth=3, 
         label='Suhu Min', color='blue', markersize=10)
ax1.fill_between(labels_x, df['Suhu Min (°C)'], df['Suhu Max (°C)'], 
                 alpha=0.2, color='orange')
ax1.set_title('Prakiraan Suhu Jakarta 7 Hari', fontsize=16, fontweight='bold')
ax1.set_xlabel('Tanggal', fontsize=12)
ax1.set_ylabel('Suhu (°C)', fontsize=12)
ax1.legend(loc='upper right')
ax1.grid(True, alpha=0.3)
ax1.tick_params(axis='x', rotation=45)

# Grafik 2: Curah Hujan & Angin
ax2.bar(labels_x, df['Curah Hujan (mm)'], alpha=0.7, 
        label='Curah Hujan', color='blue')
ax2.plot(labels_x, df['Kecepatan Angin (km/jam)'], 
         marker='D', linewidth=2, label='Kecepatan Angin', 
         color='green', markersize=8)
ax2.set_title('Prakiraan Curah Hujan & Angin Jakarta', fontsize=16, fontweight='bold')
ax2.set_xlabel('Tanggal', fontsize=12)
ax2.set_ylabel('Curah Hujan (mm)', fontsize=12, color='blue')
ax2.tick_params(axis='y', labelcolor='blue')
ax2.tick_params(axis='x', rotation=45)

# Buat sumbu y kedua untuk angin
ax2b = ax2.twinx()
ax2b.plot(labels_x, df['Kecepatan Angin (km/jam)'], 
          marker='D', linewidth=2, label='Kecepatan Angin', 
          color='green', markersize=8)
ax2b.set_ylabel('Kecepatan Angin (km/jam)', fontsize=12, color='green')
ax2b.tick_params(axis='y', labelcolor='green')

# Legend gabungan
lines1, labels1 = ax2.get_legend_handles_labels()
lines2, labels2 = ax2b.get_legend_handles_labels()
ax2.legend(lines1 + lines2, labels1 + labels2, loc='upper right')

plt.tight_layout()

# Simpan grafik sebagai gambar
plt.savefig('grafik_cuaca.png', dpi=300, bbox_inches='tight')
print("✅ Grafik berhasil dibuat dan disimpan sebagai 'grafik_cuaca.png'")

# Tampilkan grafik
plt.show()

# ============================================
# 7. SIMPAN KE EXCEL
# ============================================
print("\n⏳ Menyimpan data ke Excel...")

filename = 'prakiraan_cuaca_jakarta.xlsx'

try:
    # Buat Excel writer dengan xlsxwriter
    with pd.ExcelWriter(filename, engine='xlsxwriter') as writer:
        # Simpan data frame ke sheet 'Data Cuaca'
        df.to_excel(writer, sheet_name='Data Cuaca', index=False)
        
        # Ambil workbook dan worksheet
        workbook = writer.book
        worksheet = writer.sheets['Data Cuaca']
        
        # ============================================
        # FORMAT STYLING EXCEL
        # ============================================
        
        # Format header (bold, background biru, text putih)
        header_format = workbook.add_format({
            'bold': True,
            'text_wrap': True,
            'valign': 'top',
            'fg_color': '#4472C4',
            'font_color': 'white',
            'border': 1,
            'align': 'center'
        })
        
        # Format data (border, align center)
        cell_format = workbook.add_format({
            'border': 1,
            'align': 'center',
            'valign': 'vcenter'
        })
        
        # Format angka dengan 1 desimal
        number_format = workbook.add_format({
            'border': 1,
            'align': 'center',
            'valign': 'vcenter',
            'num_format': '0.0'
        })
        
        # Tulis header
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)
        
        # Tulis data
        for row_num, row in enumerate(df.values, start=1):
            for col_num, value in enumerate(row):
                if col_num in [2, 3, 4, 6, 7]:  # Kolom angka (suhu, hujan, angin)
                    worksheet.write(row_num, col_num, value, number_format)
                else:
                    worksheet.write(row_num, col_num, value, cell_format)
        
        # Auto-adjust column width
        for i, col in enumerate(df.columns):
            max_len = max(df[col].astype(str).map(len).max(), len(col)) + 2
            worksheet.set_column(i, i, max_len)
        
        # ============================================
        # TAMBAHKAN GRAFIK KE EXCEL
        # ============================================
        
        # Buat sheet baru untuk grafik
        chart_sheet = workbook.add_worksheet('Grafik')
        
        # Tambahkan judul di sheet grafik (Bahasa Indonesia)
        title_format = workbook.add_format({
            'bold': True,
            'font_size': 16,
            'align': 'center',
            'valign': 'vcenter',
            'fg_color': '#E6F2FF'
        })
        chart_sheet.merge_range('A1:I1', '🌤️ PRAKIRAAN CUACA JAKARTA 7 HARI', title_format)
        
        # Tambahkan informasi (Bahasa Indonesia)
        info_format = workbook.add_format({
            'font_size': 11,
            'align': 'left',
            'valign': 'vcenter'
        })
        
        # Format tanggal update dalam Bahasa Indonesia
        now = datetime.now()
        tanggal_update = f"{now.strftime('%d')} {BULAN_INDONESIA[now.strftime('%B')]} {now.strftime('%Y')} {now.strftime('%H:%M')}"
        
        chart_sheet.write('A3', f'📅 Data diperbarui: {tanggal_update} WIB', info_format)
        chart_sheet.write('A4', '📍 Lokasi: Jakarta, Indonesia (Lat: -6.21462, Lon: 106.84513)', info_format)
        chart_sheet.write('A5', '📊 Sumber Data: Open-Meteo API', info_format)
        chart_sheet.write('A6', '📈 Periode: 7 Hari ke Depan', info_format)
        
        # Insert image grafik
        chart_sheet.insert_image('A8', 'grafik_cuaca.png', {'x_scale': 0.85, 'y_scale': 0.85})
        
        # Atur lebar kolom untuk sheet grafik
        chart_sheet.set_column('A:I', 20)
    
    print(f"✅ Excel berhasil disimpan sebagai: {filename}")
    
except Exception as e:
    print(f"❌ Error menyimpan Excel: {e}")
    print("   Mencoba menyimpan ke CSV sebagai alternatif...")
    
    # Backup: simpan ke CSV
    csv_filename = 'prakiraan_cuaca_jakarta.csv'
    df.to_csv(csv_filename, index=False, encoding='utf-8')
    print(f"✅ Data disimpan sebagai CSV: {csv_filename}")
    print("   (Excel gagal, mungkin perlu install: pip install openpyxl xlsxwriter)")

# ============================================
# 8. SIMPAN JUGA KE CSV (BACKUP)
# ============================================
csv_file = 'prakiraan_cuaca_jakarta.csv'
try:
    df.to_csv(csv_file, index=False, encoding='utf-8-sig')
    print(f"✅ CSV backup disimpan sebagai: {csv_file}")
except Exception as e:
    print(f"⚠️ Gagal menyimpan CSV: {e}")

# ============================================
# 9. STATISTIK DAN INFORMASI TAMBAHAN
# ============================================
print("\n" + "="*80)
print("📊 STATISTIK CUACA 7 HARI")
print("="*80)

print(f"🌡️  Suhu Tertinggi: {df['Suhu Max (°C)'].max():.1f}°C (hari ke-{df['Suhu Max (°C)'].idxmax() + 1})")
print(f"🌡️  Suhu Terendah: {df['Suhu Min (°C)'].min():.1f}°C (hari ke-{df['Suhu Min (°C)'].idxmin() + 1})")
print(f"📊 Rata-rata Suhu: {df['Rata-rata (°C)'].mean():.1f}°C")
print(f"💧 Total Curah Hujan: {df['Curah Hujan (mm)'].sum():.1f} mm")
print(f"💨 Rata-rata Kecepatan Angin: {df['Kecepatan Angin (km/jam)'].mean():.1f} km/jam")

# Hitung hari hujan
hari_hujan = len(df[df['Curah Hujan (mm)'] > 0])
print(f"🌧️ Hari dengan Hujan: {hari_hujan} dari 7 hari")

# Prediksi kondisi terburuk
print("\n⚠️ PERINGATAN:")
if df['Suhu Max (°C)'].max() > 35:
    print("   🔴 SUHU EKSTREM! Waspada heatstroke.")
if df['Curah Hujan (mm)'].max() > 20:
    print("   🟠 HUJAN LEBAT! Waspada banjir.")

# ============================================
# 10. INFO DIREKTORI FILE
# ============================================
print("\n" + "="*80)
print("📁 FILE YANG TELAH DIBUAT:")
print("="*80)

files = ['prakiraan_cuaca_jakarta.xlsx', 'prakiraan_cuaca_jakarta.csv', 'grafik_cuaca.png']
for file in files:
    if os.path.exists(file):
        size = os.path.getsize(file)
        if size > 1024*1024:
            size_str = f"{size/(1024*1024):.2f} MB"
        elif size > 1024:
            size_str = f"{size/1024:.2f} KB"
        else:
            size_str = f"{size} bytes"
        print(f"✅ {file} - {size_str}")
    else:
        print(f"❌ {file} - Tidak ditemukan")

print("\n" + "="*80)
print("🎉 PROGRAM SELESAI!")
print("="*80)
