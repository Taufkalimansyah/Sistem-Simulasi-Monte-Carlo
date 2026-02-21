import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from tabulate import tabulate
import os

# untuk membersihkan layar terminal ketika sudah memilih menu
def clear_terminal():
    os.system('cls' if os.name == 'nt' else 'clear')

# untuk menampilkan tabel distribusi frekuensi.
def tampilan_tabel_frekuensi(title, df_parameter, df_frekuensi):
    print(f"\n{'='*80}")
    print(f"{title.upper():^80}")
    print(f"{'='*80}")

    # untuk menampilkan parameter distribusi (Min, Max, Range, dll)
    print("\nPARAMETER DISTRIBUSI:")
    parameter_data = [
        ["Minimum", f"{df_parameter.loc[0, 'Nilai']:.2f}"],
        ["Maksimum", f"{df_parameter.loc[1, 'Nilai']:.2f}"],
        ["Range", f"{df_parameter.loc[2, 'Nilai']:.2f}"],
        ["Jumlah Data", f"{int(df_parameter.loc[3, 'Nilai'])}"],
        ["Jumlah Kelas", f"{int(df_parameter.loc[4, 'Nilai'])}"],
        ["Panjang Kelas", f"{df_parameter.loc[5, 'Nilai']:.2f}"]
    ]
    print(tabulate(parameter_data, headers=["Parameter", "Nilai"],
                   tablefmt="grid", stralign="right", numalign="right"))

    # untuk menampilkan tabel distribusi frekuensi yang sudah dihitung
    print("\nDISTRIBUSI FREKUENSI:")
    frekuensi_data = []
    for _, row in df_frekuensi.iterrows():
        frekuensi_data.append([
            row['KELAS INTERVAL'],
            f"{row['NILAI TENGAH']:.2f}",
            f"{int(row['FREKUENSI'])}",
            f"{row['PROBABILITAS']:.4f}",
            f"{row['PROB KUMULATIF']:.4f}",
            row['INTERVAL ANGKA ACAK']
        ])

    print(tabulate(frekuensi_data,
                   headers=['KELAS INTERVAL', 'NILAI TENGAH', 'FREKUENSI',
                            'PROBABILITAS', 'PROB KUMULATIF', 'INTERVAL ANGKA ACAK'],
                   tablefmt="grid", stralign="right", numalign="right"))
    print(f"{'='*80}")

# untuk menampilkan tabel hasil simulasi
def tampilkan_tabel_dengan_rata_rata(title, df):
    header_widths = [len(header) for header in df.columns]
    data_widths = [df[col].astype(str).apply(len).max() for col in df.columns]
    col_widths = [max(h_w, d_w) for h_w, d_w in zip(header_widths, data_widths)]
    total_table_width = sum(col_widths) + (len(col_widths) * 3) + 1
    line_width = max(len(title) + 20, total_table_width)

    print(f"\n{'='*line_width}")
    print(f"{title.upper():^{line_width}}")
    print(f"{'='*line_width}")

    data_tabel = []

    for _, row in df.iterrows():
        row_data = []
        for col_name in df.columns:
            if col_name == 'Bulan Ke-':
                row_data.append(int(row[col_name]))
            elif 'AA' in col_name:
                row_data.append(int(row[col_name]))
            elif 'Sim.' in col_name or col_name == 'Total Volume' or col_name == 'Rata-rata/Bulan':
                row_data.append(f"{row[col_name]:.2f}")
            else:
                row_data.append(row[col_name])
        data_tabel.append(row_data)

    headers = df.columns.tolist()

    if 'Total Volume' in df.columns:
        average_total_volume = df['Total Volume'].mean()
        average_row = [''] * len(headers)
        total_volume_idx = headers.index('Total Volume')
        average_row[total_volume_idx] = f"{average_total_volume:.2f}"

    print(tabulate(data_tabel, headers=headers, tablefmt="grid", showindex=False, numalign="right"))
    print(f"{'='*line_width}")

# untuk memformat dan menampilkan tabel
def tampilan_tabel(title, df, headers="keys", tablefmt="grid"):
    print(f"\n{'='*50}")
    print(f"{title.upper():^50}")
    print(f"{'='*50}")
    print(tabulate(df, headers=headers, tablefmt=tablefmt, showindex=False))
    print(f"{'='*50}")

# untuk mengambil data historis dari file Excel
def load_Data_Historis(file_path):
    wb = load_workbook(file_path)
    ws = wb.active

    data = []
    for row in ws.iter_rows(min_row=6, max_row=41, min_col=1, max_col=4, values_only=True):
        data.append(row)

    df = pd.DataFrame(data, columns=['Bulan-Tahun', 'Besi dan Baja', 'Logam Dasar Mulia', 'Tembaga'])
    df['Bulan-Tahun'] = pd.to_datetime(df['Bulan-Tahun']).dt.strftime('%Y-%m')

    return df

# untuk menghitung tabel distribusi frekuensi
def distribusi_frekuensi(data, produk_ekspor):
    if produk_ekspor == "Besi dan Baja":
        bts_kls = [0.0, 0.1, 0.2, 0.3, 0.4, 0.5]
        frekuensi = [7, 13, 10, 3, 3]
        probabilitas = [0.19444444, 0.36111111, 0.27777778, 0.08333333, 0.08333333]
        probabilitas_kumulatif = [0.19444444, 0.55555556, 0.83333333, 0.91666667, 1.00000000]
        interval_angka = ["0-18", "19-54", "55-82", "83-90", "91-99"]

    elif produk_ekspor == "Logam Dasar Mulia":
        bts_kls = [12.6, 17.7, 22.8, 27.9, 33.0, 38.1]
        frekuensi = [3, 7, 11, 11, 4]
        probabilitas = [0.08333333, 0.19444444, 0.30555556, 0.30555556, 0.11111111]
        probabilitas_kumulatif = [0.08333333, 0.27777778, 0.58333333, 0.88888889, 1.00000000]
        interval_angka = ["0-7", "8-26", "27-57", "58-87", "88-99"]

    elif produk_ekspor == "Tembaga":
        bts_kls = [3.3, 4.3, 5.3, 6.3, 7.3, 8.3]
        frekuensi = [10, 10, 7, 5, 4]
        probabilitas = [0.27777778, 0.27777778, 0.19444444, 0.13888889, 0.11111111]
        probabilitas_kumulatif = [0.27777778, 0.55555556, 0.75000000, 0.88888889, 1.00000000]
        interval_angka = ["0-26", "27-54", "55-74", "75-87", "88-99"]

    df_frekuensi = pd.DataFrame({
        'KELAS INTERVAL': [f"{bts_kls[i]:.1f}-{bts_kls[i+1]:.1f}" for i in range(len(bts_kls)-1)],
        'NILAI TENGAH': [round((bts_kls[i] + bts_kls[i+1])/2, 2) for i in range(len(bts_kls)-1)],
        'FREKUENSI': frekuensi,
        'PROBABILITAS': probabilitas,
        'PROB KUMULATIF': probabilitas_kumulatif,
        'INTERVAL ANGKA ACAK': interval_angka
    })

    min_val = min(data)
    max_val = max(data)
    range_val = max_val - min_val
    n_data = len(data)
    n_kelas = len(bts_kls) - 1
    panjang_kelas = bts_kls[1] - bts_kls[0]

    df_parameter = pd.DataFrame({
        'Parameter': ['Minimum', 'Maksimum', 'Range', 'Jumlah Data', 'Jumlah Kelas', 'Panjang Kelas'],
        'Nilai': [min_val, max_val, range_val, n_data, n_kelas, panjang_kelas]
    })

    return df_parameter, df_frekuensi

# untuk melakukan simulasi Monte Carlo
def simulasi_monte_carlo(produk_ekspor, n_simulasi=12, seed=None):
    if seed:
        np.random.seed(seed)

    results = []
    for bulan in range(1, n_simulasi+1):
        angka_acak = np.random.randint(0, 100)

        if produk_ekspor == "Besi dan Baja":
            if 0 <= angka_acak <= 18:
                nilai = 0.05
            elif 19 <= angka_acak <= 54:
                nilai = 0.15
            elif 55 <= angka_acak <= 82:
                nilai = 0.25
            elif 83 <= angka_acak <= 90:
                nilai = 0.35
            elif 91 <= angka_acak <= 99:
                nilai = 0.45
            else:
                nilai = 0.0

        elif produk_ekspor == "Logam Dasar Mulia":
            if 0 <= angka_acak <= 7:
                nilai = 15.15
            elif 8 <= angka_acak <= 26:
                nilai = 20.25
            elif 27 <= angka_acak <= 57:
                nilai = 25.35
            elif 58 <= angka_acak <= 87:
                nilai = 30.45
            elif 88 <= angka_acak <= 99:
                nilai = 35.55
            else:
                nilai = 0.0

        elif produk_ekspor == "Tembaga":
            if 0 <= angka_acak <= 26:
                nilai = 3.8
            elif 27 <= angka_acak <= 54:
                nilai = 4.8
            elif 55 <= angka_acak <= 74:
                nilai = 5.8
            elif 75 <= angka_acak <= 87:
                nilai = 6.8
            elif 88 <= angka_acak <= 99:
                nilai = 7.8
            else:
                nilai = 0.0

        results.append({
            'Bulan Ke-': bulan,
            'Angka Acak': angka_acak,
            'Nilai Simulasi': nilai
        })

    return pd.DataFrame(results)

# untuk membuat tampilan grafik dari hasil simulasi per komoditas
def tampilkan_grafik_simulasi(df_simulasi, title):
    plt.figure(figsize=(10, 5))
    plt.plot(df_simulasi['Bulan Ke-'], df_simulasi['Nilai Simulasi'],
             marker='o', linestyle='-', linewidth=2, markersize=8)
    plt.title(f'Hasil Simulasi {title}', fontsize=14)
    plt.xlabel('Bulan Ke-', fontsize=12)
    plt.ylabel('Volume Ekspor (juta ton)', fontsize=12)
    plt.grid(True, linestyle='--', alpha=0.7)
    plt.xticks(df_simulasi['Bulan Ke-'])
    plt.tight_layout()
    plt.show()

# untuk membuat tampilan grafik total volume
def tampilkan_grafik_total_volume(df_gabungan):
    plt.figure(figsize=(10, 6))
    plt.plot(df_gabungan['Bulan Ke-'], df_gabungan['Total Volume'],
             marker='o', linestyle='-', color='blue', label='Total Volume')
    plt.title('Grafik Total Volume Ekspor per Bulan', fontsize=16)
    plt.xlabel('Bulan Ke-', fontsize=12)
    plt.ylabel('Volume Ekspor (juta ton)', fontsize=12)
    plt.grid(True, linestyle='--', alpha=0.7)
    plt.xticks(df_gabungan['Bulan Ke-'])
    plt.legend()
    plt.tight_layout()
    plt.show()

# untuk membuat tampilan grafik rata-rata
def tampilkan_grafik_rata_rata(df_gabungan):
    plt.figure(figsize=(10, 6))
    plt.plot(df_gabungan['Bulan Ke-'], df_gabungan['Rata-rata/Bulan'],
             marker='s', linestyle='--', color='green', label='Rata-rata/Bulan')
    plt.title('Grafik Rata-rata Volume Ekspor per Bulan', fontsize=16)
    plt.xlabel('Bulan Ke-', fontsize=12)
    plt.ylabel('Volume Ekspor (juta ton)', fontsize=12)
    plt.grid(True, linestyle='--', alpha=0.7)
    plt.xticks(df_gabungan['Bulan Ke-'])
    plt.legend()
    plt.tight_layout()
    plt.show()


# unutk analisis hasil simulasi
def analisis_simulasi(df_gabungan):
    insights = {}

    # bulan dengan prediksi ekspor tertinggi
    bulan_tertinggi = df_gabungan.loc[df_gabungan['Total Volume'].idxmax()]
    insights['bulan_tertinggi'] = {
        'bulan': int(bulan_tertinggi['Bulan Ke-']),
        'volume': bulan_tertinggi['Total Volume']
    }

    # produk ekspor dominan
    total_produk_ekspor = {
        'Besi dan Baja': df_gabungan['Sim. Besi Baja'].sum(),
        'Logam Dasar Mulia': df_gabungan['Sim. Lgm. Mulia'].sum(),
        'Tembaga': df_gabungan['Sim. Tembaga'].sum()
    }
    produk_ekspor_dominan = max(total_produk_ekspor, key=total_produk_ekspor.get)
    insights['produk_ekspor_dominan'] = {
        'nama': produk_ekspor_dominan,
        'total_volume': total_produk_ekspor[produk_ekspor_dominan]
    }
    insights['total_per_produk_ekspor'] = total_produk_ekspor

    # fluktuasi antar bulan
    df_gabungan['Fluktuasi'] = df_gabungan['Total Volume'].diff()
    kenaikan_terbesar = df_gabungan.loc[df_gabungan['Fluktuasi'].idxmax()]
    penurunan_terbesar = df_gabungan.loc[df_gabungan['Fluktuasi'].idxmin()]

    insights['fluktuasi'] = {
        'kenaikan_bulan': int(kenaikan_terbesar['Bulan Ke-']),
        'kenaikan_nilai': kenaikan_terbesar['Fluktuasi'],
        'penurunan_bulan': int(penurunan_terbesar['Bulan Ke-']),
        'penurunan_nilai': penurunan_terbesar['Fluktuasi']
    }

    return insights

def tampilkan_analisis_simulasi(insights):
    print(f"\n{'='*60}")
    print(f"{'ANALISIS DAN INSIGHT SIMULASI EKSPOR'.upper():^60}")
    print(f"{'='*60}")

    # prediksi tertinggi
    print("\n PREDIKSI EKSPOR TERTINGGI:")
    print(f"  - Prediksi volume ekspor total tertinggi terjadi pada Bulan ke-{insights['bulan_tertinggi']['bulan']} "
          f"dengan volume sebesar {insights['bulan_tertinggi']['volume']:.2f} juta ton.")

    # produk ekspor dominan
    print("\n PRODUK EKSPOR DOMINAN:")
    print(f"  - Produk Ekspor dengan total volume ekspor terbesar selama 12 bulan adalah "
          f"**{insights['produk_ekspor_dominan']['nama']}**.")
    print(f"  - Total volume ekspor {insights['produk_ekspor_dominan']['nama']}: "
          f"{insights['produk_ekspor_dominan']['total_volume']:.2f} juta ton.")

    # rincian total per produk ekspor
    print("\n   Rincian Total Volume per Produk Ekspor:")
    for produk_ekspor, total in insights['total_per_produk_ekspor'].items():
        print(f"   - {produk_ekspor:<18}: {total:.2f} juta ton")

    # fluktuasi antar bulan
    print("\n FLUKTUASI ANTAR BULAN:")
    print(f"  - Kenaikan volume terbesar dari bulan sebelumnya terjadi pada Bulan ke-{insights['fluktuasi']['kenaikan_bulan']}, "
          f"sebesar {insights['fluktuasi']['kenaikan_nilai']:.2f} juta ton.")
    print(f"  - Penurunan volume terbesar dari bulan sebelumnya terjadi pada Bulan ke-{insights['fluktuasi']['penurunan_bulan']}, "
          f"sebesar {abs(insights['fluktuasi']['penurunan_nilai']):.2f} juta ton.")

    print(f"\n{'='*60}")


# untuk pengujian manual
def uji_manual():
    clear_terminal()
    print("\n" + "="*50)
    print("UJI MANUAL DENGAN ANGKA ACAK".center(50))
    print("="*50)

    try:
        aa_besi = int(input("Masukkan Angka Acak untuk Besi dan Baja (0-99): "))
        aa_mulia = int(input("Masukkan Angka Acak untuk Logam Dasar Mulia (0-99): "))
        aa_tembaga = int(input("Masukkan Angka Acak untuk Tembaga (0-99): "))

        # hitung hasil simulasi untuk setiap produk
        hasil_besi = hitung_nilai_simulasi("Besi dan Baja", aa_besi)
        hasil_mulia = hitung_nilai_simulasi("Logam Dasar Mulia", aa_mulia)
        hasil_tembaga = hitung_nilai_simulasi("Tembaga", aa_tembaga)

        total_volume = hasil_besi + hasil_mulia + hasil_tembaga
        rata_rata = total_volume / 3

        # buat dataframe untuk menampilkan hasil
        data = {
            ' ': ['Angka Acak', 'Hasil Simulasi'],
            'Besi dan Baja': [aa_besi, f"{hasil_besi:.2f}"],
            'Logam Dasar Mulia': [aa_mulia, f"{hasil_mulia:.2f}"],
            'Tembaga': [aa_tembaga, f"{hasil_tembaga:.2f}"],
        }
        df_hasil = pd.DataFrame(data)

        # tampilkan tabel hasil
        print("\n" + "="*70)
        print("HASIL SIMULASI MANUAL".center(70))
        print("="*70)
        print(tabulate(df_hasil, headers='keys', tablefmt='grid', showindex=False, stralign='center'))
        print("="*70)

        # tampilkan total dan rata-rata
        print(f"\n{'Total Volume':<20}: {total_volume:.2f} juta ton")
        print(f"{'Rata-rata':<20}: {rata_rata:.2f} juta ton")
        print("="*70)

    except ValueError:
        print("\nInput tidak valid. Harap masukkan angka bulat.")
    except Exception as e:
        print(f"\nTerjadi kesalahan: {e}")

    input("\nTekan Enter untuk kembali ke menu utama...")


def hitung_nilai_simulasi(produk_ekspor, angka_acak):
    if produk_ekspor == "Besi dan Baja":
        if 0 <= angka_acak <= 18: return 0.05
        elif 19 <= angka_acak <= 54: return 0.15
        elif 55 <= angka_acak <= 82: return 0.25
        elif 83 <= angka_acak <= 90: return 0.35
        elif 91 <= angka_acak <= 99: return 0.45
    elif produk_ekspor == "Logam Dasar Mulia":
        if 0 <= angka_acak <= 7: return 15.15
        elif 8 <= angka_acak <= 26: return 20.25
        elif 27 <= angka_acak <= 57: return 25.35
        elif 58 <= angka_acak <= 87: return 30.45
        elif 88 <= angka_acak <= 99: return 35.55
    elif produk_ekspor == "Tembaga":
        if 0 <= angka_acak <= 26: return 3.8
        elif 27 <= angka_acak <= 54: return 4.8
        elif 55 <= angka_acak <= 74: return 5.8
        elif 75 <= angka_acak <= 87: return 6.8
        elif 88 <= angka_acak <= 99: return 7.8
    return 0.0


# main program
def main():
    global df_parameter_besi, df_frekuensi_besi
    global df_parameter_mulia, df_frekuensi_mulia
    global df_parameter_tembaga, df_frekuensi_tembaga

    df_gabungan_simulasi = None

    try:
        df_historis = load_Data_Historis('MOSII.xlsx')
        data_besi = df_historis['Besi dan Baja'].astype(float).tolist()
        data_mulia = df_historis['Logam Dasar Mulia'].astype(float).tolist()
        data_tembaga = df_historis['Tembaga'].astype(float).tolist()

        df_parameter_besi, df_frekuensi_besi = distribusi_frekuensi(data_besi, "Besi dan Baja")
        df_parameter_mulia, df_frekuensi_mulia = distribusi_frekuensi(data_mulia, "Logam Dasar Mulia")
        df_parameter_tembaga, df_frekuensi_tembaga = distribusi_frekuensi(data_tembaga, "Tembaga")

    except FileNotFoundError:
        print("Error: File 'MOSII.xlsx' tidak ditemukan.")
        print("Pastikan file Excel 'MOSII.xlsx' berada di direktori yang sama dengan script Python ini.")
        input("\nTekan Enter untuk keluar dari program...")
        return
    except Exception as e:
        print(f"Terjadi kesalahan saat memuat data atau menghitung distribusi frekuensi: {e}")
        input("\nTekan Enter untuk keluar dari program...")
        return

    while True:
        clear_terminal()
        print("\n" + "="*50)
        print("SISTEM SIMULASI VOLUME EKSPOR LOGAM DASAR".center(50))
        print("METODE MONTE CARLO".center(50))
        print("="*50)
        print("1. Tampilkan Data Historis")
        print("2. Distribusi Frekuensi")
        print("3. Jalankan Simulasi Monte Carlo (12 Bulan)")
        print("4. Analisis/Insight Simulasi")
        print("5. Visualisasi Grafik Hasil Simulasi")
        print("6. Uji Manual dengan Angka Acak")
        print("7. Keluar")
        print("="*50)

        pilihan = input("Pilih menu [1-7]: ")

        if pilihan == '1':
            clear_terminal()
            tampilan_tabel("DATA HISTORIS 36 BULAN", df_historis)
            input("\nTekan Enter untuk kembali ke menu utama...")

        elif pilihan == '2':
            clear_terminal()
            print("--- HASIL DISTRIBUSI FREKUENSI ---")
            tampilan_tabel_frekuensi("HASIL INDUSTRI LOGAM DASAR : BESI DAN BAJA", df_parameter_besi, df_frekuensi_besi)
            tampilan_tabel_frekuensi("HASIL INDUSTRI LOGAM DASAR : LOGAM DASAR MULIA", df_parameter_mulia, df_frekuensi_mulia)
            tampilan_tabel_frekuensi("HASIL INDUSTRI LOGAM DASAR : TEMBAGA", df_parameter_tembaga, df_frekuensi_tembaga)
            input("\nTekan Enter untuk kembali ke menu utama...")

        elif pilihan == '3':
            clear_terminal()
            print("--- MENJALANKAN SIMULASI MONTE CARLO ---")

            df_simulasi_besi = simulasi_monte_carlo("Besi dan Baja")
            df_simulasi_mulia = simulasi_monte_carlo("Logam Dasar Mulia")
            df_simulasi_tembaga = simulasi_monte_carlo("Tembaga")

            # menggabungkan hasil simulasi dengan nama kolom
            df_gabungan = pd.DataFrame({
                'Bulan Ke-': range(1, 13),
                'AA Besi Baja': df_simulasi_besi['Angka Acak'],
                'Sim. Besi Baja': df_simulasi_besi['Nilai Simulasi'],
                'AA Lgm. Mulia': df_simulasi_mulia['Angka Acak'],
                'Sim. Lgm. Mulia': df_simulasi_mulia['Nilai Simulasi'],
                'AA Tembaga': df_simulasi_tembaga['Angka Acak'],
                'Sim. Tembaga': df_simulasi_tembaga['Nilai Simulasi'],
            })
            df_gabungan['Total Volume'] = (
                df_gabungan['Sim. Besi Baja'] +
                df_gabungan['Sim. Lgm. Mulia'] +
                df_gabungan['Sim. Tembaga']
            )
            df_gabungan['Rata-rata/Bulan'] = df_gabungan['Total Volume'] / 3

            df_gabungan_simulasi = df_gabungan.copy()

            tampilkan_tabel_dengan_rata_rata("HASIL SIMULASI MONTE CARLO 12 BULAN", df_gabungan_simulasi)
            print("\nSimulasi selesai. Anda sekarang dapat melihat analisis atau visualisasi.")
            input("\nTekan Enter untuk kembali ke menu utama...")

        elif pilihan == '4':
            clear_terminal()
            if df_gabungan_simulasi is None:
                print("Analisis belum tersedia.")
                print("Harap jalankan Simulasi Monte Carlo (Menu 3) terlebih dahulu.")
            else:
                insights = analisis_simulasi(df_gabungan_simulasi)
                tampilkan_analisis_simulasi(insights)

            input("\nTekan Enter untuk kembali ke menu utama...")

        elif pilihan == '5':
            clear_terminal()
            if df_gabungan_simulasi is None:
                print("Visualisasi belum tersedia.")
                print("Harap jalankan Simulasi Monte Carlo (Menu 3) terlebih dahulu.")
            else:
                print("--- VISUALISASI GRAFIK HASIL SIMULASI ---")

                df_visualisasi_besi = pd.DataFrame({
                    'Bulan Ke-': df_gabungan_simulasi['Bulan Ke-'],
                    'Nilai Simulasi': df_gabungan_simulasi['Sim. Besi Baja']
                })
                df_visualisasi_logam = pd.DataFrame({
                    'Bulan Ke-': df_gabungan_simulasi['Bulan Ke-'],
                    'Nilai Simulasi': df_gabungan_simulasi['Sim. Lgm. Mulia']
                })
                df_visualisasi_tembaga = pd.DataFrame({
                    'Bulan Ke-': df_gabungan_simulasi['Bulan Ke-'],
                    'Nilai Simulasi': df_gabungan_simulasi['Sim. Tembaga']
                })

                tampilkan_grafik_simulasi(df_visualisasi_besi, "Besi dan Baja")
                tampilkan_grafik_simulasi(df_visualisasi_logam, "Logam Dasar Mulia")
                tampilkan_grafik_simulasi(df_visualisasi_tembaga, "Tembaga")
                tampilkan_grafik_total_volume(df_gabungan_simulasi)
                tampilkan_grafik_rata_rata(df_gabungan_simulasi)

            input("\nTekan Enter untuk kembali ke menu utama...")

        elif pilihan == '6':
            uji_manual()

        elif pilihan == '7':
            clear_terminal()
            print("Terima kasih telah menggunakan program ini.")
            break

        else:
            print("Pilihan tidak valid. Silakan masukkan angka antara 1 sampai 7.")
            input("\nTekan Enter untuk melanjutkan...")

if __name__ == "__main__":
    main()