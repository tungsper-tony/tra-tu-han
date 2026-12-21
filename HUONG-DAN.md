# Tra từ tiếng Trung: Add-in cho Word, Excel, PowerPoint

Bôi đen một hoặc nhiều chữ Hán, khung bên phải sẽ hiện:
- **Pinyin** (có dấu thanh) của cả đoạn và từng từ
- **Âm Hán Việt**
- **Nghĩa tiếng Việt** (từ điển CVDICT, khoảng 122.000 mục, có cả giản thể và phồn thể)
- **Cách viết**: hoạt hình thứ tự nét, số nét, bộ thủ tô đỏ, và chế độ **Tập viết** (tự viết bằng chuột hoặc bút)
- Nút 🔊 để nghe phát âm (cần máy có giọng đọc tiếng Trung)

Add-in tự tách câu thành từ. Ví dụ 我爱学习汉语 → 我 / 爱 / 学习 / 汉语.

---

## Bước 1: Đưa add-in lên mạng (miễn phí, làm một lần)

Office chỉ chạy add-in từ một địa chỉ HTTPS, nên cần đưa các file lên GitHub Pages.

1. Tạo tài khoản tại https://github.com (nếu chưa có). Nhớ **tên đăng nhập** của bạn.
2. Bấm **New repository**, đặt tên đúng là `tra-tu-han`, chọn **Public**, rồi bấm **Create repository**.
3. Trong file `manifest.xml`, mở bằng Notepad, dùng **Replace All** để thay `YOUR-GITHUB-USERNAME` bằng tên đăng nhập GitHub của bạn rồi lưu lại.
4. Tải file lên repo: bấm **uploading an existing file**, rồi kéo thả vào trang.
   - GitHub chỉ nhận tối đa 100 file mỗi lần, nên chia làm **2 lần**:
     - Lần 1: thư mục `dict`, `lib`, `assets`, `licenses` và các file lẻ (`taskpane.html`, `taskpane.js`, `taskpane.css`, `manifest.xml`, `HUONG-DAN.md`). Bấm **Commit changes**.
     - Lần 2: thư mục `strokes`. Bấm **Commit changes**.
   - Kéo thả **thư mục** (đừng mở thư mục ra rồi kéo file) để giữ đúng cấu trúc.
5. Vào **Settings → Pages**. Ở mục *Branch* chọn `main` và `/ (root)`, rồi bấm **Save**.
6. Đợi khoảng 1–2 phút, rồi mở thử `https://TEN-CUA-BAN.github.io/tra-tu-han/taskpane.html?q=你好`.
   Nếu thấy nghĩa của 你好 là đã xong.

## Bước 2: Cài vào Office

### Cách A: Office trên web (dễ nhất, dùng tài khoản Microsoft 365 / Outlook)
1. Mở Word tại https://www.office.com và mở một tài liệu bất kỳ.
2. Vào **Home** (hoặc **Insert**) → **Add-ins** → **More Add-ins** → **My Add-ins** → **Upload My Add-in**.
3. Chọn file `manifest.xml` đã sửa ở Bước 1, rồi bấm **Upload**.

### Cách B: Word / Excel / PowerPoint trên Windows
1. Tạo một thư mục, ví dụ `C:\OfficeAddins`, rồi chép `manifest.xml` vào đó.
2. Bấm chuột phải vào thư mục → **Properties → Sharing → Share…** → **Share**.
   Ghi lại đường dẫn mạng, ví dụ `\\TEN-MAY\OfficeAddins`.
3. Mở Word → **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**.
4. Dán đường dẫn `\\TEN-MAY\OfficeAddins` vào ô *Catalog Url* → **Add catalog** → tick **Show in Menu** → **OK**.
5. Đóng hẳn Word rồi mở lại.
6. **Home → Add-ins → More Add-ins → SHARED FOLDER**, chọn **Tra từ tiếng Trung** → **Add**.

Một lần cài này dùng được cho cả Excel và PowerPoint.

### Cách C: Office trên Mac
Chép `manifest.xml` vào thư mục:
`~/Library/Containers/com.microsoft.Word/Data/Documents/wef`
(tạo thư mục `wef` nếu chưa có; với Excel thay `Word` bằng `Excel`, với PowerPoint thay bằng `Powerpoint`).
Mở lại Word → **Home → Add-ins** → chọn add-in.

## Cách dùng
- Trên thẻ **Home** sẽ có nút **Tra từ Hán**. Bấm vào để mở khung bên phải.
- Bôi đen chữ Hán bất kỳ, kết quả hiện ngay. Bỏ tick *Tự tra khi bôi đen* nếu muốn tạm tắt.
- Có thể gõ hoặc dán chữ vào ô tìm kiếm rồi bấm **Tra**.
- **▶ Viết**: xem lại thứ tự nét. **✍️ Tập viết**: tự viết từng nét; viết sai 2 lần sẽ có gợi ý.

## Ghi chú
- Mỗi lần tra chỉ tải phần từ điển cần dùng (vài trăm KB), nên khá nhẹ.
- Đoạn bôi đen dài quá 60 ký tự sẽ chỉ tra 60 ký tự đầu. Phần nét viết hiện tối đa 20 chữ.
- Nguồn dữ liệu:
  - Từ điển [CVDICT](https://github.com/ph0ngp/CVDICT) (CC BY-SA 4.0)
  - Âm Hán Việt từ [hanviet-pinyin-words](https://github.com/ph0ngp/hanviet-pinyin-words) (MIT)
  - Nét viết [Hanzi Writer](https://hanziwriter.org) (MIT); dữ liệu nét từ Make Me a Hanzi (Arphic Public License, xem thư mục `licenses`)
