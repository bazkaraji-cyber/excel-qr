package main

import (
	"encoding/csv"
	"fmt"
	"log"
	"math"
	"net/http"
	"os"
	"path/filepath"
	"strings"

	"github.com/signintech/gopdf"
	"github.com/skip2/go-qrcode"
	"github.com/xuri/excelize/v2"
)

// Produk model
type Produk struct {
	Nama string
	Kode string
}

// readCSV reads CSV file and returns list of Produk (assumes header di baris pertama)
func readCSV(path string) ([]Produk, error) {
	f, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	r := csv.NewReader(f)
	rows, err := r.ReadAll()
	if err != nil {
		return nil, err
	}

	var list []Produk
	for i, row := range rows {
		if i == 0 {
			continue // skip header
		}
		if len(row) >= 2 {
			list = append(list, Produk{Nama: row[0], Kode: row[1]})
		}
	}
	return list, nil
}

// readExcel reads first sheet of Excel and returns list of Produk
func readExcel(path string) ([]Produk, error) {
	f, err := excelize.OpenFile(path)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	sheets := f.GetSheetList()
	if len(sheets) == 0 {
		return nil, fmt.Errorf("tidak ada sheet di file excel")
	}
	rows, err := f.GetRows(sheets[0])
	if err != nil {
		return nil, err
	}

	var list []Produk
	for i, row := range rows {
		if i == 0 {
			continue // skip header
		}
		if len(row) >= 2 {
			list = append(list, Produk{Nama: row[0], Kode: row[1]})
		}
	}
	return list, nil
}

// drawDashedRect draws a dashed rectangle by drawing short line segments
func drawDashedRect(pdf *gopdf.GoPdf, x, y, w, h, dash, gap float64) {
	pdf.SetLineWidth(0.5)
	// top
	n := int(math.Ceil(w / (dash + gap)))
	for i := 0; i < n; i++ {
		sx := x + float64(i)*(dash+gap)
		ex := sx + dash
		if ex > x+w {
			ex = x + w
		}
		pdf.Line(sx, y, ex, y)
	}
	// bottom
	for i := 0; i < n; i++ {
		sx := x + float64(i)*(dash+gap)
		ex := sx + dash
		if ex > x+w {
			ex = x + w
		}
		pdf.Line(sx, y+h, ex, y+h)
	}
	// left
	m := int(math.Ceil(h / (dash + gap)))
	for i := 0; i < m; i++ {
		sy := y + float64(i)*(dash+gap)
		ey := sy + dash
		if ey > y+h {
			ey = y + h
		}
		pdf.Line(x, sy, x, ey)
	}
	// right
	for i := 0; i < m; i++ {
		sy := y + float64(i)*(dash+gap)
		ey := sy + dash
		if ey > y+h {
			ey = y + h
		}
		pdf.Line(x+w, sy, x+w, ey)
	}
}

// generatePDF creates PDF from list of Produk
func generatePDF(list []Produk, output string) error {
	pdf := gopdf.GoPdf{}
	pdf.Start(gopdf.Config{PageSize: *gopdf.PageSizeA4})

	// tambahkan font (pastikan fonts/Roboto-Regular.ttf ada)
	if err := pdf.AddTTFFont("Roboto", "fonts/Roboto.ttf"); err != nil {
		return fmt.Errorf("gagal load font: %v", err)
	}

	// parameter desain
	cols, rows := 5, 7
	pageW := gopdf.PageSizeA4.W
	pageH := gopdf.PageSizeA4.H
	boxW := pageW / float64(cols)
	boxH := pageH / float64(rows)
	innerMargin := 12.0        // margin dalam tiap kotak (pt)
	fontSize := 10             // ukuran font (pt)
	avgCharWidthFactor := 0.60 // estimasi lebar rata-rata karakter (relatif ke fontSize)
	maxQrLimit := 140.0        // batas maksimal ukuran QR (pt)

	// siap mulai halaman
	pdf.AddPage()
	if err := pdf.SetFont("Roboto", "", fontSize); err != nil {
		return err
	}

	// helper untuk wrap kata ke beberapa baris (menangani unicode)
	splitToChunksByRunes := func(s string, n int) []string {
		var parts []string
		runes := []rune(s)
		for i := 0; i < len(runes); i += n {
			end := i + n
			if end > len(runes) {
				end = len(runes)
			}
			parts = append(parts, string(runes[i:end]))
		}
		return parts
	}

	wrapWords := func(text string, maxChars int) []string {
		if maxChars <= 0 {
			return []string{text}
		}
		words := strings.Fields(text)
		var lines []string
		cur := ""
		for _, w := range words {
			curRunes := len([]rune(cur))
			wRunes := len([]rune(w))
			if cur == "" {
				if wRunes <= maxChars {
					cur = w
				} else {
					parts := splitToChunksByRunes(w, maxChars)
					// semua kecuali terakhir kita push langsung
					if len(parts) > 1 {
						lines = append(lines, parts[:len(parts)-1]...)
						cur = parts[len(parts)-1]
					} else {
						cur = parts[0]
					}
				}
			} else {
				if curRunes+1+wRunes <= maxChars {
					cur = cur + " " + w
				} else {
					lines = append(lines, cur)
					if wRunes <= maxChars {
						cur = w
					} else {
						parts := splitToChunksByRunes(w, maxChars)
						if len(parts) > 1 {
							lines = append(lines, parts[:len(parts)-1]...)
							cur = parts[len(parts)-1]
						} else {
							cur = parts[0]
						}
					}
				}
			}
		}
		if cur != "" {
			lines = append(lines, cur)
		}
		return lines
	}

	// loop produk
	for i, p := range list {
		col := i % cols
		row := (i / cols) % rows

		x := float64(col) * boxW
		y := float64(row) * boxH

		// gambar dashed border (kurangi sedikit ukuran agar ada spacing antar kotak)
		drawDashedRect(&pdf, x+6, y+6, boxW-12, boxH-12, 4, 4)

		// kalkulasi ukuran QR berdasarkan lebar inner area
		innerWidth := boxW - 2*innerMargin
		// QR gunakan 60% dari innerWidth atau maxQrLimit (pilih yang lebih kecil)
		qrSize := math.Min(maxQrLimit, innerWidth*0.6)

		// posisi QR: tengah horizontal, agak ke atas di dalam kotak
		xQR := x + (boxW-qrSize)/2
		yQR := y + innerMargin

		// buat file QR sementara
		qrFile := filepath.Join(os.TempDir(), fmt.Sprintf("qr_%d.png", i))
		if err := qrcode.WriteFile(p.Kode, qrcode.Medium, int(qrSize), qrFile); err != nil {
			return err
		}
		// gambar QR
		pdf.Image(qrFile, xQR, yQR, &gopdf.Rect{W: qrSize, H: qrSize})
		_ = os.Remove(qrFile)

		// ---- teks produk (wrap) ----
		// hitung maxChars berdasarkan estimasi lebar karakter
		avgCharWidth := avgCharWidthFactor * float64(fontSize) // perkiraan lebar 1 karakter (pt)
		maxChars := int((boxW - 2*innerMargin) / avgCharWidth)
		lines := wrapWords(p.Nama, maxChars)

		// atur font & ukuran baris
		if err := pdf.SetFont("Roboto", "", fontSize); err != nil {
			return err
		}
		lineHeight := float64(fontSize) * 1

		// startY: letakkan teks beberapa pt setelah QR
		startY := yQR + qrSize + 8
		// area vertikal tersedia untuk teks: dari startY sampai bottom minus innerMargin
		availHeight := y + boxH - innerMargin - startY
		maxLines := int(math.Floor(availHeight / lineHeight))
		if maxLines < 1 {
			maxLines = 1
		}

		// jika lines lebih banyak dari area, potong dan tambahkan "..."
		if len(lines) > maxLines {
			lines = lines[:maxLines]
			last := lines[len(lines)-1]
			//pastikan ada ruang untuk "..."
			ru := []rune(last)
			if len(ru) > 5 {
				last = string(ru[:len(ru)-1]) + "..."
			} else {
				last = "..."
			}
			lines[len(lines)-1] = last
		}

		// gambar setiap baris, rata tengah di area box
		for li, ln := range lines {
			yLine := startY + float64(li)*lineHeight
			pdf.SetX(x + innerMargin)
			pdf.SetY(yLine)
			pdf.CellWithOption(&gopdf.Rect{W: boxW - 2*innerMargin, H: lineHeight}, ln, gopdf.CellOption{Align: gopdf.Center})
		}

		// page break kalau penuh
		if (i+1)%(cols*rows) == 0 && i+1 < len(list) {
			pdf.AddPage()
			if err := pdf.SetFont("Roboto", "", fontSize); err != nil {
				return err
			}
		}
	}

	return pdf.WritePdf(output)

}

func uploadHandler(w http.ResponseWriter, r *http.Request) {
	if r.Method == "GET" {
		html := `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>QR Code Generator</title>
<style>
    body {
        font-family: Arial, sans-serif;
        background: #f8f9fa;
        display: flex;
        justify-content: center;
        align-items: center;
        height: 100vh;
        margin: 0;
    }
    .container {
        background: #ffffff;
        padding: 30px;
        border-radius: 12px;
        box-shadow: 0px 4px 12px rgba(0,0,0,0.1);
        text-align: center;
        width: 400px;
    }
    h2 {
        margin-bottom: 20px;
        color: #333;
    }
    input[type="file"] {
        margin: 15px 0;
    }
    input[type="submit"] {
        background-color: #007bff;
        color: white;
        border: none;
        padding: 10px 20px;
        border-radius: 6px;
        cursor: pointer;
        font-size: 14px;
    }
    input[type="submit"]:hover {
        background-color: #0056b3;
    }
    p {
        margin-top: 15px;
        font-size: 13px;
        color: #666;
    }
</style>
</head>
<body>
    <div class="container">
        <h2>Upload CSV / XLSX Produk</h2>
        <form enctype="multipart/form-data" action="/" method="post">
            <input type="file" name="file"><br>
            <input type="submit" value="Upload & Generate PDF">
        </form>
        <p>Contoh file: produk.csv atau produk.xlsx<br>
        Header wajib: "Nama Produk", "Kode"</p>
    </div>
		</body></html>`
		w.Write([]byte(html))
		return
	}

	// POST
	file, header, err := r.FormFile("file")
	if err != nil {
		http.Error(w, err.Error(), http.StatusBadRequest)
		return
	}
	defer file.Close()

	// simpan file sementara
	tmpPath := filepath.Join(os.TempDir(), header.Filename)
	out, err := os.Create(tmpPath)
	if err != nil {
		http.Error(w, "gagal membuat file sementara: "+err.Error(), http.StatusInternalServerError)
		return
	}
	_, err = out.ReadFrom(file)
	out.Close()
	if err != nil {
		http.Error(w, "gagal menyimpan file: "+err.Error(), http.StatusInternalServerError)
		return
	}

	var list []Produk
	ext := filepath.Ext(tmpPath)
	if ext == ".csv" || ext == ".CSV" {
		list, err = readCSV(tmpPath)
	} else {
		list, err = readExcel(tmpPath)
	}
	if err != nil {
		http.Error(w, "gagal membaca file: "+err.Error(), http.StatusInternalServerError)
		return
	}

	output := filepath.Join(os.TempDir(), "output_qr.pdf")
	if err := generatePDF(list, output); err != nil {
		http.Error(w, "gagal generate PDF: "+err.Error(), http.StatusInternalServerError)
		return
	}

	// kirim file PDF sebagai attachment
	w.Header().Set("Content-Type", "application/pdf")
	w.Header().Set("Content-Disposition", "attachment; filename=output_qr.pdf")
	http.ServeFile(w, r, output)
}

func main() {
	http.HandleFunc("/", uploadHandler)
	fmt.Println("Server berjalan di http://localhost:8080")
	log.Fatal(http.ListenAndServe(":8080", nil))
}
