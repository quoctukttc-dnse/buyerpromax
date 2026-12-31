# Nguyên tắc dò của công cụ Inbound SAP (v11.40)

Tài liệu này mô tả **chính xác** cách công cụ tìm và so khớp dữ liệu, để bạn kiểm tra lại được
mọi con số nó đưa ra. Không có "thông minh" gì cả — chỉ là một chuỗi luật ưu tiên, chạy theo
đúng thứ tự dưới đây, dừng ở luật đầu tiên cho kết quả.

---

## 0. Chuẩn hóa chuỗi — nền tảng của mọi phép so

Trước khi so bất cứ thứ gì, chuỗi được đưa về dạng chuẩn:

```
norm(s) = viết HOA toàn bộ + xóa MỌI khoảng trắng
```

Ví dụ: `"Main label LB 5731 C/509"` → `MAINLABELLB5731C/509`

Nhờ vậy `LB 5731`, `LB5731`, `lb  5731` đều như nhau. Dấu `/`, `-`, `#` **được giữ nguyên**
vì chúng mang thông tin (`C/509`, `C/1`, `54A2#QB4`).

Số tiền/số lượng: `5.249` và `1,034` đều hiểu là dấu phân cách nghìn → `5249`, `1034`.

---

## 1. Nhận diện loại file (theo nội dung, không theo tên)

Mỗi file được chấm điểm bằng cách đếm số cụm từ đặc trưng xuất hiện bên trong:

| Loại | Cụm từ tìm |
|---|---|
| Hóa đơn | `HÓA ĐƠN GIÁ TRỊ GIA TĂNG`, `VAT INVOICE`, `KÝ HIỆU`, `TIỀN THUẾ`, `NGƯỜI BÁN HÀNG`, `ĐVT` |
| Packing list | `PACKING LIST`, `DESPATCH NOTE`, `LABEL REF`, `CTN NO`, `OUR REF`, `DELIVERY METHOD` |
| File inbound | `purchasing document`, `invoice quantity`, `over tolerance qty`, `act. gds mvmnt date`, `external delivery id` |
| PO SCAF-SCAX | `po no scax`, `po follow up`, `order quantity`, `agreed lead-time`, `pr no.` |

Điểm cao hơn thắng. Đó là lý do file tên `IN C26TVN2088 PKL DBVN229768.pdf` (có chữ "PKL")
vẫn được nhận đúng là hóa đơn.

## 2. Ghép hóa đơn ↔ packing list ↔ inbound

Chấm điểm **mọi cặp** rồi gán từ cặp điểm cao nhất xuống (không duyệt lần lượt từng hóa đơn,
vì như thế hóa đơn đứng trước sẽ giành mất file của hóa đơn sau):

| Tín hiệu | Điểm |
|---|---|
| Cùng thư mục | +6 |
| Tên file chứa số hóa đơn (`2088`) | +3 |
| Cùng số *Despatch Note* (`DBVN229768`) — chỉ packing list | +4 |
| Tỉ lệ PO trùng nhau — chỉ inbound | +0 → +3 |

Nếu cả hóa đơn và file đều có thư mục mà **khác thư mục** → loại thẳng, trừ khi tên file
chứa số hóa đơn.

---

## 3. Đọc hóa đơn PDF

PDF không có "ô" như Excel — pdf.js chỉ trả về từng mẩu chữ kèm tọa độ (x, y). Công cụ gom các
mẩu có cùng `y` (sai số ≤ 3pt) thành một dòng, sắp theo `x`, dựng lại bố cục gần giống bản in,
rồi mới bóc dữ liệu.

**Số hóa đơn** = `Ký hiệu` + `#` + `Số` đệm 8 chữ số → `1C26TVN` + `2204` → `1C26TVN#00002204`

**Ngày** = `Ngày (date) 08 tháng (month) 09 năm (year) 2026` → `08.09.2026` (ghi dạng text)

**Mã hàng** = phần nằm giữa dấu `/` **đầu tiên** và `//`:

```
Nhãn vải đã in/ LB 5731 Main C/509 // TRI0007000
                └──── mã hàng ────┘    └─ PO ─┘
```

Hai trường hợp bất thường đã xử lý:
- **Mã bị xuống dòng**: `… thông minh/ LM-` ⏎ `RFIDST22 // TRIMMINGVN-0708` → nối lại thành `LM-RFIDST22`.
- **Mã nằm SAU dòng số lượng** (bố cục 3 dòng của hóa đơn Viettel) → gán ngược lên dòng vừa tạo.

**Số lượng / đơn giá / thành tiền** = ba số liên tiếp sau chữ `Cái`.

---

## 4. Tra PO

1. Lấy **mọi mã** dạng chữ-số trong dòng mô tả.
2. Tra lần lượt trong cột **PO No ScaX** của `PO SCAF-SCAX.xlsx` → ra **PO No.** (`TRIMMINGVN-0725` → `TRI0004600`).
3. Không thấy → tra tiếp trong cột **PO No.** (trường hợp hóa đơn ghi thẳng PO ScaF như `TRI0007000`).
4. Vẫn không thấy → trạng thái `LỖI`, ghi rõ đã dò cả hai cột.

PO tìm được dùng để **lọc cột A** (`Purchasing Document`) của file inbound. Mọi bước sau chỉ
làm việc trong phạm vi các dòng của PO đó.

---

## 5. Tìm đúng dòng inbound cho một item — phần quan trọng nhất

### 5.1. Sinh biến thể mã hàng (chi tiết → chung)

Mã trên hóa đơn và mã trong SAP hầu như không bao giờ viết giống nhau, nên công cụ sinh ra
nhiều cách viết rồi thử lần lượt. Với `LB 5731 Main C/509`:

| # | Biến thể | Cách tạo |
|---|---|---|
| 1 | `LB5731MAINC/509` | nguyên mã, bỏ dấu cách |
| 2 | `LB5731MAINC509` | bỏ luôn dấu `/` |
| 3 | `LB5731MAINC0509` | đổi `/` thành `0` (SAP hay viết `C01` thay cho `C/1`) |
| 4 | `LB05731MAINC/509`… | thêm số 0 vào phần số |
| 5 | `LB5731` | **gốc** = chữ đầu + số, bỏ hết phần đuôi |
| 6 | `LB05731` | gốc có đệm 0 |

Thử từ trên xuống trong `Material Description` **+** `Specification` (đã chuẩn hóa), **dừng ở
biến thể đầu tiên tìm thấy dòng nào**. Càng ở trên càng chắc chắn.

> Đây là cách `LB 07780 C/1` (hóa đơn) khớp được với `LB7780C01` (SAP).

### 5.2. Lọc bằng từ khóa trong mã

Sau khi có tập dòng, lọc tiếp bằng **mọi từ ≥ 3 chữ cái** có trong mã hàng: `MAIN`, `CARE`,
`ANGEL`, `PINK`… Chỉ lọc nếu kết quả còn lại **không rỗng và ít hơn trước** — nghĩa là lọc
không bao giờ làm mất sạch dữ liệu.

Ví dụ thật của hóa đơn 2204:

```
"LB 5731 Main C/509" · PO TRI0007000
  biến thể trúng: LB5731          (vì SAP viết "Main label LB 5731 C/509" — chữ Main đứng TRƯỚC)
  trước lọc:  [LB care label 5731 C/509]  +  [Main label LB 5731 C/509]
  từ khóa lọc: MAIN
  → chọn: Main label LB 5731 C/509 = 1 dòng, 7.071 pcs   ✓ đúng số lượng hóa đơn
```

### 5.3. Phân xử khi hai item cùng PO giành nhau một dòng

Đây là chỗ luật 5.1 + 5.2 chưa đủ: `LB 5731 C/509` (không có chữ Main) vẫn nằm gọn bên trong
`MAINLABELLB5731C/509`, nên nó có thể bắt nhầm dòng Main.

Khi trong cùng một PO có **nhiều dòng hóa đơn cùng giành một dòng inbound**, chấm điểm quyền
sở hữu:

| Tín hiệu | Điểm |
|---|---|
| Biến thể mã khớp càng chi tiết (vị trí càng trên bảng 5.1) | 10 → 2 |
| Dòng inbound có chứa từ khóa của **chính mã này** | +2 mỗi từ |
| Dòng inbound mang từ khóa của **item khác** trong cùng PO | **−6** mỗi từ |

Dòng inbound thuộc về item điểm cao nhất; item thua **đi tìm lại** trong phần chưa ai chiếm.

```
PO TRI0006400 có cả "Main label LB 5731 C/509" (10.628) lẫn "LB care label 5731 C/509" (8.736)

"LB 5731 Main C/509" : biến thể LB5731 (4đ) + MAIN có mặt (+2) = 6
"LB 5731 C/509"      : biến thể LB5731C/509 (10đ) − MAIN của item khác (−6) = 4
→ dòng Main thuộc về item Main; item còn lại tìm lại → nhận dòng care 8.736 ✓
```

Kết quả **không phụ thuộc thứ tự** hai dòng trên hóa đơn.

### 5.4. Vẫn mơ hồ → dùng số lượng, hoặc cảnh báo

Nếu chỉ có **một** dòng hóa đơn (không có item nào để so kè) mà inbound vẫn còn nhóm khác cùng
họ mã:

- Gom các nhóm theo mô tả, tính tổng số lượng từng nhóm.
- **Đúng một nhóm** có tổng bằng số lượng hóa đơn → chọn nhóm đó, ghi rõ *"đã chọn nhóm có tổng
  số lượng khớp hóa đơn"* trong ghi chú.
- Không nhóm nào khớp (hoặc nhiều nhóm cùng khớp) → **không đoán**, gắn cảnh báo
  *"Mã hàng chưa đủ phân biệt"* kèm danh sách nhóm còn lại và số lượng của chúng để bạn kiểm tra tay.

### 5.5. Mã hàng không hề có trong inbound → ghép theo đơn giá

Một số mã nội bộ của ITL không xuất hiện ở đâu trong file inbound (ví dụ `LM-RFIDST22` trong khi
SAP ghi *"MYSTERE Sticker … Le Mystere Rfid Sticker"*). Khi đó, nếu cặp **(PO + đơn giá)** là
duy nhất trong hóa đơn, công cụ lấy toàn bộ dòng của PO có đúng `Gross Price` đó, và ghi chú
*"Ghép theo đơn giá"*. Không duy nhất → không ghép, báo `THIẾU DÒNG`.

---

## 6. Số lượng của hóa đơn

- Số lượng lấy từ cột **Invoice Quantity (V)**.
- Nếu **cả nhóm** dòng đó đều trống → trạng thái `CHƯA ĐIỀN SL HĐ`, **không** tự lấy cột `Quantity`
  (trừ khi bạn tick tùy chọn tương ứng). Dòng có `V = 0` trong nhóm đã điền được coi là **không
  thuộc hóa đơn** và không được ghi số hóa đơn.

---

## 7. Đối chiếu packing list theo size

Packing list ghi size dạng `<size nội bộ>/<size quốc tế>`, có thể xuống dòng giữa chừng:

| Trên packing list | Hiểu là |
|---|---|
| `XS/XP` | `XS` |
| `S-DD/P-DD` | `S-DD` |
| `XL/XXL / XG/XXG` | `XL/XXL` |
| `M-DD/M-` ⏎ `DD` | `M-DD` |

Quy tắc: nếu có dấu `/` **có khoảng trắng hai bên** thì cắt ở đó; nếu không thì cắt ở dấu `/`
đầu tiên. Phần bên trái là size, đem so thẳng với cột `Size` của inbound.

Mã invoice của packing list (`54A2`, `7VWB`, `34Y5`…) lấy từ `Specification` theo mẫu `/<MÃ>#`,
dùng để chỉ so đúng nhóm hàng tương ứng.

---

## 8. Đối chiếu giá trị

| So cái gì | Cách so | Khi lệch |
|---|---|---|
| Đơn giá | Đơn giá hóa đơn ↔ `Gross Price` của các dòng đã ghép | `LỆCH GIÁ TRỊ` — **cảnh báo đỏ** |
| Thành tiền | Thành tiền hóa đơn ↔ `Σ (Invoice Qty × Gross Price + Surcharge)` | chỉ so **khi số lượng đã khớp**, vì lệch SL thì đương nhiên lệch tiền |
| Tổng tiền | `Cộng tiền hàng` trên hóa đơn ↔ tổng inbound của **các dòng đã điền SL** | banner đỏ nếu do sai đơn giá; banner vàng nếu do thiếu dòng / lệch SL |

---

## 9. Thứ tự kết luận trạng thái

Xét lần lượt, dừng ở điều kiện đầu tiên đúng:

1. Không tra được PO → `LỖI`
2. Chưa có file inbound → `CHƯA CÓ INBOUND`
3. Không tìm được dòng nào → `THIẾU DÒNG`
4. Đơn giá sai (hoặc thành tiền sai khi SL đã khớp) → `LỆCH GIÁ TRỊ` 🔴
5. Cả nhóm chưa điền Invoice Quantity → `CHƯA ĐIỀN SL HĐ`
6. SL inbound ≠ SL hóa đơn → `LỆCH SL`
7. Inbound khớp hóa đơn nhưng packing list lệch → `LỆCH PKL`
8. Còn lại → `KHỚP`

---

## 10. Những gì công cụ **không** làm (phần trimming)

- Không sửa file inbound ngoài hai cột `Invoice Number` và `Invoice date`.
- Không tự thêm dòng vào file inbound, kể cả khi file PO có dòng đó.
- Không tự chia số lượng theo size.
- Không đoán khi mã hàng mơ hồ — luôn báo để bạn quyết.
- Không đọc được PDF scan thành ảnh (không có lớp text).


---
---

# PHẦN II — CHỦ HÀNG VẢI (từ v9, 28.09.2026)

Vải đi theo một đường riêng: chứng từ là **Excel**, không phải PDF, và hóa đơn + packing list
nằm **trong cùng một file**. Vì vậy phần này không dùng lại bất kỳ luật nào của mục 3–7 ở trên;
phần trimming hoàn toàn không đổi.

## V0. Chuẩn hóa cho vải

```
AZ(s)    = viết HOA + bỏ MỌI ký tự không phải chữ/số
WORDS(s) = các từ chữ-số dài ≥ 3 ký tự
```

Khác với `norm()` của trimming (giữ `/ - #`), vải **bỏ luôn** dấu `/ - _` vì mỗi bên viết một
kiểu: `IVORY ACH658-110` ↔ `IVORY ACH 658-110`, `BLACK / S0381-A` ↔ `BLACK-S0381-A`.

Hai bẫy của file Excel chứng từ, đã xử lý:

- **Ô rich-text** trả về object chứ không phải chuỗi → phải ghép các đoạn `richText` lại.
- **Ô gộp dọc**: dòng dưới của vùng gộp vẫn trả về giá trị của dòng trên, làm một dòng hàng bị
  đếm hai lần (BLAO). Công cụ **chỉ đọc ô gộp ở đúng dòng chủ**, các dòng còn lại coi như trống.

## V1. Nhận diện chủ hàng (theo nội dung, không theo tên file)

| Chủ hàng | Dấu hiệu |
|---|---|
| `TECHWORK` — Fujian Techwork | có sheet `Packing List` + trong 30 dòng đầu có `QTY/M` và `SURCHARGE` |
| `BLAO` — New Style Vietnam | có `11. PO Number` và `Quantity/Unit` |
| `HYU` — Quanzhou Hengyu | có `Marks & Nos.` và `Inv. No.` |

Không khớp cả ba → file được đưa trở lại quy trình nhận diện của trimming (inbound / PO / hóa đơn PDF).

## V2. Đọc chứng từ

| | TECHWORK | BLAO | HYU |
|---|---|---|---|
| Số & ngày HĐ | nhãn `INVOICE NO.` / `INVOICE DATE`, giá trị ở **dòng ngay dưới** | nhãn `8. No & Date of invoice`, dòng dưới | `Inv. No.:` và `Date:` trên cùng một dòng |
| Bảng hàng | dòng có `PO NO.` … `AMOUNT` | dòng có `11. PO Number` | dòng có `Marks & Nos.` |
| Đơn vị | lấy từ tiêu đề `QTY/M` → **M** | không ghi → **KG** (số thứ nhất), mét là số thứ hai | dòng dưới tiêu đề: `Yards` → **YD** |
| Phụ phí | **một cột** `SURCHARGE($)` | **một dòng riêng** `SURCHARGE:` | không có |
| Thành tiền HĐ | `SL × đơn giá + phụ phí` | `SL × đơn giá` | `SL × đơn giá` |
| Chi tiết cây | sheet `Packing List`: `Lot No.` + `Rolls #` + `Ttl/M` | sheet `PACKING` chỉ tổng theo màu; chi tiết cây nằm ở các sheet lô `Y92296`… | sheet `码单`: `LOT#` + `Roll/No.` + `Yard` |

Ngày tháng nhận cả 4 dạng: serial Excel (`46282` → 17.09.2026), ô Date thật, `dd/mm/yyyy`,
và `Sep 28th` — dạng cuối thiếu năm nên **lấy năm từ serial/ngày khác trong cùng workbook**.

Cột PO, mã article, màu, lô trong packing list được **kéo xuống (forward-fill)** khi ô trống,
đúng như cách người ta trình bày bảng.

## V3. Chuẩn hóa số PO — luật bù 0

```
poSap(x) = chữ cái + phần số, bỏ 0 đầu rồi bù lại cho đủ 7 chữ số
```

- `TEC002400` → `TEC0002400` ✔ (hóa đơn Techwork thiếu một số 0 — lỗi thật, đã gặp)
- `SRV0000400`, `HYU0001700`, `TEC0001500` → giữ nguyên

Nếu sau khi bù 0 **vẫn** không có PO đó trong file inbound, công cụ thử tra qua file
`PO SCAF-SCAX.xlsx` (nếu có). Không có file đó thì báo `LỖI` kèm câu nhắc thả thêm file PO.

## V4. Tìm đúng dòng inbound — khóa **PO + article + màu**

Không thể chỉ dùng article: PO `TEC0002400` có **hai dòng cùng article `DA-DPS0001`**, chỉ khác
màu (SILVER SATIN / SANDSHELL). Thứ tự:

1. **Lọc theo PO** đã chuẩn hóa.
2. **Lọc theo article**: `AZ(article)` phải nằm trong `Material Description`, `Specification`
   hoặc `Supplier Ref`. Article lấy từ đầu phần mô tả, cắt ở `" - "` (khoảng trắng hai bên),
   ở 2+ khoảng trắng, hoặc ở `-FAB`:
   `HY-N403420FDY-FAB  NY/SP` → `HY-N403420FDY` · `SROPSJ11-OGC160 - FAB ORGA` → `SROPSJ11-OGC160`.
   Không dòng nào khớp article → dùng cả PO làm tập ứng viên.
3. **Chấm điểm màu** (`colorScore` × 3), cộng thêm:
   - `Lapdip Color` của inbound có từ đầu tiên (≥6 ký tự) xuất hiện trong mô tả/mã màu hóa đơn: **+2**
   - đơn giá trùng: **+1**
4. Lấy **các dòng điểm cao nhất**. Nhiều hơn một dòng → `CẦN KIỂM TAY`, **không tự điền**.

`colorScore` cho điểm theo thang từ chắc chắn đến mờ nhạt (v10) — so trên chuỗi đã bỏ
mọi ký tự không phải chữ/số:

| Điểm | Tình huống | Ví dụ thật |
|---|---|---|
| 10 | giống hệt, hoặc cùng lõi màu + cùng đuôi "matching w <style>" (v11.56) | `UGW MARINE matching color w F25-LCST-004` ↔ y hệt · `S4G ZELIG matching w F25-LCST-005` ↔ `S4G ZELIG MATCHING COLOR W F25-LCST-005` |
| 9 | một bên là **tiền tố** của bên kia (một bên có đuôi "matching", bên kia không → tối đa 5, v11.56) | `ROSEWATER` ↔ `ROSEWATER - WNLI0857429-E` · `SILVER SATIN` ↔ `SILVER SATIN-0500552` |
| 8 | một bên **nằm trong** bên kia | `BLACK 19-4201TSX` ⊂ `…SOLID BLACK 19-4201 TSX_NLK107341 SHADE C` |
| 7 | tên màu inbound có trong **mô tả** của chứng từ | |
| 6 | trùng **lõi màu** (đã bỏ phần "matching color w F25-LCST-004", ngoặc, "Non organic"…) | `UGW MARINE matching color w F25-LCST-004` ↔ `UGW MARINE matching w F25-LCST-005` |
| 5 | lõi màu chứa nhau | |
| 4 | **mọi từ** của lõi màu inbound có trong chứng từ (kể cả đảo thứ tự) | `POWDERED SUGAR 11-4002TSX` ↔ `…SOLID11-4002 TSX … Powdered Sugar` |
| 3 | quá nửa số từ của lõi màu | `332 CALM MINT 薄荷绿` ↔ `CALM MINT-S4805-A` |
| 0 | còn lại | `SILVER SATIN` ↔ `SANDSHELL-0802609` |

Điểm cao **thắng tuyệt đối**: nhờ vậy `UGW MARINE matching color w F25-LCST-004` (10 điểm)
tách được khỏi `UGW MARINE matching w F25-LCST-005` (6 điểm) — hai màu khác nhau của cùng
một loại vải bo.

Mã màu (`COLOUR CODE` trên hóa đơn) **không** dùng làm điều kiện, chỉ làm điểm phụ — vì dữ liệu
thật cho thấy nó khi trùng khi không (`TLP24050384-H` vs `TLP24050383-OK F`).

## V5. Số lượng — lấy theo đơn vị của **file inbound**

File inbound lấy từ PO nên `Base Unit of Measure` là đơn vị chuẩn. Hóa đơn phải cho đúng con số
cùng đơn vị đó:

- inbound **KG** → lấy số kí (BLAO: `483.7`, không lấy `1638.6` mét)
- inbound **M** → lấy số mét (Techwork)
- inbound **YD** → lấy số yard (Hengyu)

Không có con số đúng đơn vị → `SAI ĐƠN VỊ`, không so bừa.

Công cụ **ghi cột `Invoice Quantity`** theo hóa đơn, vì SAP xuất file inbound với cột này bằng
số **còn lại của PO** chứ không phải số đã giao. Ghi chú luôn nói rõ: *"Đã ghi Invoice Quantity
= 889.6 (file có sẵn 915)"*.

## V6. Dung sai — chỗ khác trimming nhiều nhất

```
còn được nhận = Over Tolerance Qty − Delivered Qty
```

- `SL hóa đơn ≤ còn được nhận` → đạt
- vượt `Quantity` nhưng còn trong dung sai → `KHỚP (trong dung sai)` 🟡 **không phải lỗi**
- vượt dung sai → `VƯỢT DUNG SAI` 🔴 **SAP sẽ báo lỗi khi import**
- ít hơn `Quantity` → `KHỚP (giao thiếu)` 🟡 giao từng đợt, bình thường

Ví dụ thật: PO `TEC0001500` có `Quantity` 242, `Over Tolerance` 266.933, đã giao 5 → còn nhận
261.933; hóa đơn 261.2 → **đạt, sát mép**. Còn PO `HYU0001800` có `Over Tolerance` = 300 = `Quantity`
(0% dung sai) nhưng hóa đơn 302 → **VƯỢT DUNG SAI**, dù hợp đồng bán ghi ±5%.

## V7. Đối chiếu lô / cây vải (thay cho size)

Gộp các nhóm packing list có **cùng PO + màu khớp ≥ 2 điểm**, so tổng với số lượng hóa đơn.
Lệch thì liệt kê từng lô. Báo cáo có thêm sheet **`CHI TIET LO`**: hóa đơn · PO · item · lô ·
số cây · số lượng lô · đơn vị · SL hóa đơn · kết quả.

Một màu có thể nằm trong **nhiều lô** (BLAO: TEMPEST = `Y92296` 422.7 kg + `Y92387` 61 kg =
483.7 kg đúng bằng hóa đơn), và số cây có thể đánh lại từ 1 trong mỗi lô (Hengyu) — đều xử lý được.

## V8. Đối chiếu giá trị

- Đơn giá hóa đơn vs `Gross Price` — lệch là 🔴 `LỆCH GIÁ TRỊ`
- Thành tiền: Techwork so với `SL × Gross Price + Surcharge Item`; BLAO và Hengyu so với
  `SL × Gross Price` (phụ phí là dòng riêng, không nằm trong thành tiền từng dòng)
- Sai số cho phép: 0.02 với USD, 1 đồng với VND

## V9. Thứ tự kết luận trạng thái (vải)

1. Chưa có file inbound → `CHƯA CÓ INBOUND`
2. PO không có trong inbound → `LỖI`
3. Không dòng nào khớp article + màu → `THIẾU DÒNG`
4. Nhiều dòng cùng điểm cao nhất → `CẦN KIỂM TAY`
5. Đơn vị không so được → `SAI ĐƠN VỊ`
6. Đơn giá / thành tiền lệch → `LỆCH GIÁ TRỊ` 🔴
7. Vượt dung sai → `VƯỢT DUNG SAI` 🔴
8. Packing list ≠ hóa đơn → `LỆCH PKL` 🟡
9. Vượt `Quantity` nhưng trong dung sai → `KHỚP (trong dung sai)`
10. Ít hơn `Quantity` → `KHỚP (giao thiếu)`
11. Còn lại → `KHỚP`

Ba trạng thái bắt đầu bằng `KHỚP` đều được tính là **đạt**, không vào cột "dòng cần xem lại".

## V10. Những gì công cụ **không** làm với vải

- Không tự chọn khi có nhiều dòng inbound cùng điểm → `CẦN KIỂM TAY`.
- Không đổi đơn vị (không tự quy mét ↔ kí ↔ yard).
- Không phân bổ phụ phí dòng riêng của BLAO vào từng dòng hàng — phụ phí đã nằm đúng dòng trong
  file inbound do SAP xuất ra.
- Không sửa gì trong file inbound ngoài `Invoice Number`, `Invoice date`, `Invoice Quantity`.


---
---

# PHẦN III — J&H YUBO và INKAVA (từ v10, 30.09.2026)

## Y. J&H Yubo — packing list nội bộ kèm đơn giá

Chứng từ là **một sheet `PKL`**: mỗi dòng là **một lô (Lot)** của một mã vải + màu, kèm đơn
giá và thành tiền. Không có hóa đơn riêng.

**Y1. Nhận diện:** trong 30 dòng đầu có cả `SCAVI CODE` và `PACKING LIST`.

**Y2. Đọc:**

| Trường | Nguồn |
|---|---|
| Số hóa đơn | ô có nhãn `HD:` (thường còn trống) |
| Ngày hóa đơn | ô có nhãn `Ngày xuất HD:` |
| Mã vải | cột `SCAVI CODE` — trùng với **đầu** cột `Material` của inbound (`MFKNSJSL0520` ⊂ `MFKNSJSL0520089`) |
| Màu | cột `Color` |
| Lô | cột `Lot`, số cây ở `Số lượng (ROLL)` |
| Số lượng | cột **`Cân nặng (KG)`** (đơn vị KG) |
| Đơn giá / thành tiền | `Đơn giá (Price)` · `AMOUNT` (VND, `SL × đơn giá`) — dòng trống AMOUNT xem **Y9** (FOC) |
| Tổng | dòng `Tổng cộng:` — cột AMOUNT là tiền hàng, cột kế bên là tiền có VAT |

**Gộp dòng:** nhiều lô cùng (SCAVI CODE + màu) được **cộng lại thành một dòng đối chiếu**,
vì trong file inbound chúng là cùng một dòng PO. Danh sách lô vẫn giữ để in ra sheet `CHI TIET LO`.

**Cột "comment":** cột nào có chữ `comment` trong tiêu đề (vd `Mỹ Ngọc comment 29Sep`) **không**
được dùng làm số lượng; nếu khác cột `Cân nặng` thì chỉ **ghi chú nhắc** trong báo cáo.
(Dữ liệu thật: lô `YB260808028A` ghi 104,7 ở cột Cân nặng nhưng 76,7 ở cột comment.)

**Y3. Ô PO ghi nhiều mã** — `J&H0009000 / J&H0008500 / J&H0009100 / J&H0009400 / J&H0009700`.
Công cụ tách ra tất cả và dò trong cả 5 PO.

**Y4. Chia PO theo FIFO — luật quan trọng nhất của Yubo.**
Cùng một mã Material (vd `MFKNSJSL0520089`) có thể nằm trong 2–4 PO. Dữ liệu **không** nói được
PO nào, nên:

> Sắp các PO ứng viên theo số PO tăng dần, lấp đầy `Over Tolerance Qty − Delivered Qty` của PO
> nhỏ nhất trước, thừa thì tràn sang PO kế tiếp. Trạng thái `KHỚP (chia nhiều PO)`, ghi rõ chia
> bao nhiêu cho PO nào, và có sheet **`PHAN BO PO`** để kiểm/sửa.
>
> **Từ v11.58:** PO có **đơn giá đúng bằng hóa đơn** lấp trước (rồi mới đến thứ tự số PO); và khi
> dòng được chọn (nhờ điểm đơn giá) **không đủ chỗ**, các dòng **cùng số Material** ở những PO khác
> ghi trên chứng từ được mở thêm để chia tiếp → trạng thái `CHIA NHIỀU PO (KHÁC GIÁ)` (vàng), ghi rõ
> phần dư đi PO nào với đơn giá nào; buyer quyết định tăng SL PO hay chấp nhận lệch giá.
>
> **Từ v10.2:** dòng PO nào đã **giao đủ** (`Delivered ≥ Quantity`) thì xếp xuống cuối — chỉ dùng
> phần dung sai còn lại của nó khi các dòng còn mở không đủ chỗ. Trước đó một dòng 44,8 kg bị
> cắt thành 5,848 kg (ghi vào PO `J&H0008500` đã giao 354,4/343,095) + 38,952 kg, nay vào thẳng
> một dòng của `J&H0009000`.

Phần đã chia của một dòng inbound được **trừ vào chỗ còn lại** của dòng đó, nên hai dòng hóa đơn
khác nhau không cùng giành một chỗ.

**Y5. Số hóa đơn — ba tình huống** (v10.1):

| Tình huống | Công cụ làm gì |
|---|---|
| Ô `HD:` trống | vẫn xuất, để trống cột `Invoice Number`, nhãn vàng *"chưa có số HĐ"* |
| Ô `HD:` chỉ có số (vd `1728`) | điền luôn `1728`, nhãn vàng *"thiếu ký hiệu HĐ"* — vì SAP cần cả ký hiệu |
| Thả kèm **file PDF hóa đơn GTGT** | ghép với file PKL và điền đủ `1C26TYY#00001728` + đúng ngày trên hóa đơn |

**Ghép hóa đơn PDF với file PKL** (sửa ở v10.2): các file PKL của cùng chủ hàng đều ghi **hết** số
PO giống nhau, nên chỉ dựa vào số PO là ghép sai. Thứ tự ưu tiên:

| Dấu hiệu | Điểm |
|---|---|
| số trong ô `HD:` trùng số hóa đơn trên PDF (`1728` ⊂ `00001728`) | **+5** |
| ngày (`Ngày xuất HD:`) trùng ngày hóa đơn | **+3** |
| mỗi số PO của PKL xuất hiện trong nội dung PDF | +1 |
| cùng thư mục | +0,5 |

**Phải có ít nhất một trong hai dấu hiệu đầu**, nếu không thì không ghép. Chấm điểm toàn cục rồi gán
từ cặp điểm cao nhất xuống, nên hai file PKL không giành nhau một hóa đơn. File PDF đã dùng cho
chứng từ vải thì **không** hiện thành một hóa đơn riêng nữa.

**Đối chiếu với hóa đơn GTGT:** so `Cộng tiền hàng` trên PDF với tổng thành tiền của các dòng PKL.
Khớp thì ghi "khớp" trong báo cáo; lệch quá dung sai thì **cảnh báo đỏ**.
(Dữ liệu thật: PKL `Sep 26.9_4 Bulk HD1728` có 10.944,1 KG / 1.890.286.944 đ — khớp đúng hóa đơn
`1C26TYY#00001728`.)

**Y6. Chọn bản xuất inbound.** Tên file SAP có dấu thời gian (`ZMME0032_20260926042733`). Thả nhiều
bản thì chọn bản có **ngày gần ngày hóa đơn nhất** (≤2 ngày +2,5 điểm · ≤7 ngày +1), sau tỉ lệ trùng PO.

**Y7. Phân xử màu "matching".** Một mã vải có thể có nhiều màu chỉ khác nhau ở phần đuôi:
`GH0 ARGENT CHINE HEATHER Bros B12B` · `… matching w F25-LCST-004` · `… matching w F25-LCST-005`.
Lõi màu của cả ba giống nhau, nên khi lõi trùng thì so tiếp **phần sau chữ "matching"**:
khớp **+1**, khác nhau **−2**, một bên có một bên không **−1**. Nhờ vậy dòng đúng thắng rõ rệt
(6 điểm so với 4 và 3) thay vì cả ba bằng 5 điểm rồi phải `CẦN KIỂM TAY`.

**Y8. Nhóm lô ghép bằng khóa chính xác.** Vì nhóm packing list của Yubo do chính công cụ sinh ra từ
các dòng hàng, việc ghép dùng **khóa (SCAVI CODE + màu)** chứ không dò mờ theo màu — nếu dò mờ thì
`GH0 … Bros B12B` và `GH0 … matching w F25-LCST-004` sẽ gộp lô của nhau và báo `LỆCH PKL` oan.

**Y9. Hàng FOC — có nhận nhưng không tính tiền** (v11.5). Lô ghi số kg nhưng ô `AMOUNT` trống, kèm ghi chú
`FOC trong roll 8` (hoặc `free of charge` / `miễn phí`):

> - **Số lượng:** vẫn cộng vào dòng đối chiếu và ghi vào `Invoice Quantity` (hàng đã thực nhận, tính vào
>   dung sai PO).
> - **Thành tiền:** so `(SL − SL FOC) × đơn giá PO` với tổng `AMOUNT` của chứng từ — không nhân đơn giá
>   cho phần FOC. Ghi chú dòng nói rõ "Gồm … KG không tính tiền (lô … FOC)".
> - Dòng trống `AMOUNT` mà **không** có chữ FOC → vẫn loại khỏi phép so tiền nhưng thêm cảnh báo
>   "không ghi thành tiền — kiểm lại".

Dữ liệu thật: `Test nhap inb - 8Oct` — `MFKNSJSL0520 · 70V FARINE` lô `YB260629057` 183 kg
(30.316.329 đ) + 6,5 kg FOC. Trước v11.5 công cụ tính 189,5 × 165.663 = 31.393.138,5 đ và báo
`SAI GIÁ TRỊ` lệch 1.076.809,5 đ (đúng bằng 6,5 kg FOC) — hóa đơn thật ra không sai.

## I. Inkava — hóa đơn PDF + packing list Excel theo PO

Đây là chủ hàng **trimming** (nhãn), không phải vải: hóa đơn GTGT dạng PDF như ITL, nhưng packing
list là file Excel riêng **cho từng PO** và có sẵn mã SAP.

**I1. Hóa đơn — dạng mô tả khác.** Trên hóa đơn ITL mã hàng nằm giữa `/` và `//`. Inkava thì:

```
PODUY0095800- Label L56xW20MM-          ← PO ở dòng TRƯỚC
1 PCS 16.988,00 100 1.698.800           ← dòng số lượng
ALABPRWV0228                            ← mã hàng ở dòng SAU
```

> Nhận ra bằng: bảng hàng (từ dòng "Tên hàng hóa" đến dòng "Cộng tiền hàng") **không có** dấu
> `//` nhưng **có** dòng khớp `PO<chữ><số>`. Khi đó PO lấy từ ngữ cảnh trước dòng số lượng, mã
> hàng lấy ở dòng sau (token dạng `[A-Z]{3,}\d{3,}` cuối cùng, bỏ token chứa chính mã PO).

Cũng bổ sung hai cách đọc đầu hóa đơn: `Số: 00000614` (không có chữ "No.") và
`Ngày29tháng09năm2026` (không có chữ "date").

**I2. Packing list Excel theo PO.** Nhận ra bằng dòng tiêu đề (12 dòng đầu) có `Material Code` +
`Quantity` + ít nhất 2 trong `Spec.` / `Order No` / `Supp. Ref.` / `Size` — tiêu đề bị dính số 0 khi chủ
hàng sửa tay (`0 Size`, `0 Spec.`, `0 Order No`) vẫn nhận. Đọc: `Material Code | Description | Supp. Ref. |
Order No | Reference | [Story] | Size | Spec. | Quantity` (cột `Quantity` **đầu tiên**; cột thứ hai thường
là công thức cộng nhóm). Một hóa đơn nhiều PO → thả nhiều file, công cụ gắn theo số PO.

> **Số PO** (v11.4), theo thứ tự: ô `PO No: DUY…` → ô ghi trơn `DUY0081000` phía trên dòng tiêu đề →
> tên file (`DUY0081000-sl in thuc te.xlsx`). Trước v11.4 bắt buộc có `PO No:`; file thiếu ô này bị bộ
> đọc chung hiểu nhầm thành một "hóa đơn" tên `Material Code` và hóa đơn thật mất packing list.

**I2b. Nhiều sheet — sheet nào là số thực giao** (v11.4). File Inkava thường có sheet `Sheet` = danh sách
**theo PO** (mã SAP đầy đủ) và các sheet đặt tên theo khổ nhãn (`89-45`, `51-38`, `10-15`, `7-10`) = số
**thực giao**. Công cụ đọc **mọi** sheet có dòng tiêu đề hợp lệ, mỗi dòng nhớ tên sheet; sheet không có
bảng (`Sheet1` chỉ có mô tả) bị bỏ qua.

> Với từng dòng hóa đơn, gom các dòng packing list cùng mã rồi lần lượt thử từng sheet — **ưu tiên sheet
> thực giao trước `Sheet`** — lấy sheet đầu tiên có tổng **bằng** SL hóa đơn. Không sheet nào khớp → thử
> nhóm `Order No` trong từng sheet (luật I4) → vẫn không → dùng sheet gần nhất và cảnh báo ⚠ kèm tổng
> từng sheet.

Dữ liệu thật (HĐ `1C26TKV#00000636`): `DUY0090300` mã `PSTIPAPR1095` — `Sheet` 791, `51-38` 756 = hóa
đơn; `DUY0081000` mã `PSTIPAPR0032` — `Sheet` 4.095, `10-15` 3.948 = hóa đơn.

**I2c. Dòng bị lọc ẩn** (v11.4). Dòng ẩn có hai nghĩa: *không giao* (ô `Total:` dùng `SUBTOTAL(9,…)` nên
không cộng dòng ẩn — sheet `51-38` ẩn 5 dòng size 40C–40G) hoặc chỉ *đang lọc để xem* (`Sheet` của
`DUY0081000` còn bật lọc `Order No = 90016110`). Không đoán được, nên mỗi sheet có dòng ẩn sinh **hai
phương án** — "bỏ dòng lọc ẩn" (thử trước) và "mọi dòng" — rồi chọn phương án có tổng khớp hóa đơn như
I2b, ghi rõ trong ghi chú.

**I3. Điền Invoice Quantity cho TỪNG dòng inbound.** Vì packing list có đủ
`Material Code + Size + Spec`, công cụ ghép đúng từng dòng inbound và điền số lượng — không phải
điền tay 30–90 dòng. Khóa ghép: `Material + Size + Specification`, dự phòng `Material + Size`.

> **Mã gốc 12 ký tự** (v11.4): sheet thực giao hay ghi `PSTIPAPR0003` trong khi inbound là
> `PSTIPAPR0003011` (đuôi size) → so theo **tiền tố** bằng độ dài mã trên packing list.
>
> **Không cộng trùng** (v11.4): lượt 1 chia cho các dòng inbound khớp đủ `Material + Size + Spec`
> (nhiều dòng cùng khóa → lấp theo `Quantity` từng dòng, dòng cuối nhận phần còn lại); lượt 2 các dòng
> inbound còn lại chỉ lấy **phần còn dư** của packing list cùng `Material + Size`. Trước đây dòng rơi vào
> khóa dự phòng nhận lại toàn bộ tổng size → `PSTIPAPR0032` ra 4.448 thay vì 3.948.
Dòng inbound không có trong packing list thì không được điền và bị loại khỏi file import
(nếu tick "chỉ giữ các dòng thuộc hóa đơn").

**I4. Packing list gộp nhiều Order No.** Dữ liệu thật: `DUY0095800 revise 2` có 83 dòng, tổng
29.742 trong khi hóa đơn ghi 16.988 (và dòng `Total:` trong file cũng ghi 16.988 — tổng cũ chưa
cập nhật).

> Luật: nếu tổng packing list ≠ số lượng hóa đơn mà có **đúng một** nhóm `Order No` cộng lại bằng
> số lượng hóa đơn → lấy nhóm đó và nói rõ trong ghi chú (ở đây là `112568 P27` = 16.988).
> Không nhóm nào khớp → báo `LỆCH SL` kèm bảng tổng theo từng Order No.

**I5. PO lấy từ file inbound.** Nếu mã PO không tra được qua `PO SCAF-SCAX.xlsx` nhưng chính cột
A của file inbound đã có mã đó → dùng luôn (loại PO ghi là `inbound`).

## Thay đổi khác của v10

- Dò mã hàng nay tìm trong cả cột **`Material`** của inbound, không chỉ `Material Description` +
  `Specification` (cần cho Inkava và Yubo).
- Số PO chuẩn hóa nhận cả ký tự `&` trong tiền tố (`J&H0009000`).
- Nhóm packing list phải khớp **cả mã article**, không chỉ màu — vì một màu (`UGW MARINE`) dùng
  cho nhiều loại vải.
- Trạng thái mới: `KHỚP (chia nhiều PO)`. `CẦN KIỂM TAY` nay chỉ dùng khi các dòng ứng viên
  **khác mã Material** (mơ hồ thật), không dùng cho trường hợp cùng mã ở nhiều PO.
- Fujian Techwork bán cho cả SCAVI và B'LAO SPORT — cùng một mẫu chứng từ, không cần thêm gì.

---

## Thay đổi của v10.2 (05.10.2026)

- **Bỏ dòng rác của file SAP.** File `ZMME0032_*.xlsx` đôi khi còn một dòng chỉ có một ô lẻ
  (vd dòng 424 chỉ có `Over Tolerance Qty = 100,001`, không có số PO). Trước đây dòng này
  **sống sót vào file import** vì bộ đọc bỏ qua các dòng không có PO nên nó không nằm trong danh
  sách cần xóa. Nay khi tick *"chỉ giữ các dòng thuộc hóa đơn"*, mọi dòng không được ghi số lượng
  đều bị xóa, kể cả dòng rác.
- **Đối chiếu tổng số lượng độc lập.** Trước đây công cụ ghi số lượng của chứng từ vào inbound rồi
  so chính con số đó → luôn "khớp". Nay so dòng **`Tổng cộng`** trên chứng từ với **tổng
  `Invoice Quantity` thực sự đã ghi vào file inbound**; lệch là cảnh báo đỏ
  *"LỆCH TỔNG SỐ LƯỢNG"*, và sheet `TONG HOP` có ba cột mới: `Tổng SL chứng từ` ·
  `Tổng SL ghi inbound` · `Lệch SL`.
- Chia FIFO bỏ qua dòng PO đã giao đủ (xem Y4).
- Ghép hóa đơn PDF ↔ PKL theo số `HD:` và ngày (xem Y5).

---

## Thay đổi của v10.3 (07.10.2026) — hóa đơn ITL đổi cách ghi PO

Từ 10.2026 hóa đơn của ITL (ký hiệu `1C26TVN`, bản Viettel) **ghi thẳng PO ScaF** sau dấu `//`
thay cho mã ScaX kiểu cũ:

```
cũ :  … / LB 5873 // TRIMMINGVN-0725      → phải tra bảng PO SCAF-SCAX
mới:  … / VCH101F // TRI0012500           → đã là PO SAP
      … / LB 6620 // TRI0010400
```

Vì luật dò PO cũ chỉ nhận dạng `TRIMMINGVN-xxxx` (regex `[A-Z]{4,}-\d{3,5}`) nên với hóa đơn mới
mã PO **không đọc được**, mọi dòng ra `THIẾU FILE PO` và **"Xuất danh sách PO" ra 0 PO**.

**Sửa:** thêm một bước nữa vào `resolvePo`, chạy sau hai bước tra bảng:

> Nếu trong mô tả có token đúng dạng **2–6 chữ cái + đúng 7 chữ số** (`TRI0012500`, `TEC0002400`,
> `DUY0094000`) thì dùng luôn làm PO SAP, **không cần file PO SCAF-SCAX**. Loại PO ghi là
> `ScaF (sẵn trên hóa đơn)`.

Hai chi tiết phải cẩn thận:

- `PODUY0095800` (Inkava dán liền chữ PO) cũng đúng dạng 5 chữ + 7 số → phải **bỏ hai chữ `PO`
  đầu** khi phần còn lại vẫn đúng dạng, nếu không sẽ tra ra một mã PO không tồn tại.
- Mã PO tra được nhưng **không có trong cột A của file inbound** → tự dò lại theo cột A
  (trước đây chỉ dò khi hoàn toàn không tra được).

Ngoài ra: đọc thêm mã PO ngay sau `//` vào trường `po` của dòng hàng để báo cáo hiện đúng mã, và
**một `Despatch Note` chia thành nhiều hóa đơn thì các hóa đơn đó dùng chung một packing list**
(bộ `DBVN230276` được chia cho hai hóa đơn `2564` và `2565`; trước đây hóa đơn thứ hai bị mất
packing list vì mỗi file chỉ được gán cho một hóa đơn).

---

## Thay đổi của v10.4 (07.10.2026) — mất nhóm size đầu tiên của packing list

**Triệu chứng:** hóa đơn `1C26TVN#00002566`, item `LB 6742` — hóa đơn 500, inbound 500, nhưng
**SL packing chỉ 400** → báo `LỆCH PKL`; bảng size cho thấy `XS: inbound 100 / packing 0`.

**Nguyên nhân.** Packing list `DBVN230292` không ghi mã invoice trên từng dòng size (size ghi trần
`XS - 100 PCS`), nên công cụ dùng luật dự phòng. Sau khi nối các dòng pdf lại, đoạn text là:

```
… 5100747450 LB 6742 XS - 100 PCS S - 100 PCS M - 100 PCS …
```

Luật dự phòng bắt được cụm `LB 6742 XS - 100 PCS`, thấy phần "size" chứa mã nhãn `LB 6742` nên
**loại cả cụm** — và vì bộ dò tiếp tục từ sau cụm đã loại, **100 cái size XS bị mất luôn**. Bốn
size còn lại (`S`, `M`, `L`, `XL`) đứng sau một size khác nên không dính mã nhãn, vẫn đọc được →
ra đúng 400.

**Sửa:** thay vì loại cả cụm, **cắt bỏ phần tới hết mã nhãn** rồi lấy phần còn lại làm size
(`LB 6742 XS` → `XS`). Chỉ bỏ qua khi sau khi cắt không còn gì.

**Ảnh hưởng tốt ngoài dự kiến:** bộ ATUS cũ cũng bớt một cảnh báo sai —
`1C26TVN#00002095 / LB 6620 / TRI0005700` trước đây báo `LỆCH PKL` (hóa đơn 853 / packing 794);
nay packing đọc đủ **853**, đúng bằng hóa đơn. Chênh 59 chính là nhóm size đầu tiên bị mất.

---

# PHẦN IV — BỘ ĐỌC CHUNG cho chủ hàng chưa có mẫu riêng (từ v11, 07.10.2026)

Từ v11, mọi file Excel/PDF **không** thuộc 6 mẫu riêng (ITL, Inkava, Techwork, BLAO, HYU, Yubo)
đều được thử bằng **bộ đọc chung**. Bộ đọc này không biết trước bố cục của chủ hàng; nó tìm bảng
hàng bằng từ khoá, rồi dùng **chính dữ liệu của file inbound** (mã Material, PO, Supplier Ref,
màu, lapdip, spec, size) để nhận ra từng dòng chứng từ. Kết quả vẫn đi qua đúng bộ đối chiếu
của vải (PHẦN II) nên trạng thái, dung sai, báo cáo, file INB giống hệt.

Đã kiểm thử với 31 bộ chứng từ (danh sách 07.10.2026): Capital Tricot, Carvico, Suzhou Celeb,
Cheung Hing, Chuangjie, Derun, DJIC, Dongguan Uwork, Freetex VN, Fujian Baikai, Fujian Honggang,
Hing Yip, Hoa Nghiêm Vina, Best Pacific, China Junye, Luen Hing, Pioneer Elastic, PT Winnersumbiri,
S&M International, Seamless Solutions, Stretchline, SunPo, Yibei, Brugnoli, AIM High, Chain Guan
(KNE) — tất cả đọc được và điền đúng theo số người đã điền tay trong inbound (trừ các dòng người
điền từ nguồn khác). PDF dạng ảnh (scan) từ v11.1 được đọc bằng **OCR** (G9): Paddies, Prestige,
SunPo CI, hoá đơn Brugnoli đọc được; Vanessa không (con dấu đè lên bảng). Excel 97-2003 `.xls`
(Vinity) từ v11.2 được tự chuyển sang `.xlsx` trong trình duyệt (G10). **Không đọc được**: Freetex PKL
(.doc), Showwin (thư mục rỗng).

## G1. Nhận diện vai trò file

| File | Cách nhận |
|---|---|
| Inbound SAP | như cũ (`purchasing document`…) — luôn thử trước |
| Mẫu riêng | như cũ (`fabProfile`, PKL Excel theo PO, hoá đơn ITL/Inkava) |
| **Excel chung** | sheet có dòng tiêu đề bảng (≥ 2 cột nhận ra, trong đó có cột số lượng). Sheet có cột **giá/thành tiền** → *hoá đơn*; không có giá (hoặc tên sheet PACK/PKL/PL/装箱) → *packing list* |
| **PDF chung** | trang có tiêu đề `INVOICE`/`FATTURA`/`COMMERCIAL INVOICE` → hoá đơn; `PACKING LIST`/`DELIVERY NOTE`/`PHIẾU ĐÓNG HÀNG` → packing list; `PROFORMA INVOICE` → **bỏ qua**; `HÓA ĐƠN GIÁ TRỊ GIA TĂNG` → hoá đơn GTGT (xem G4) |
| PDF dạng ảnh | tổng số ký tự < 40 → báo *"PDF dạng ảnh (scan)"*, không xử lý |
| `.xls`, `.doc` | báo *"Lưu dưới dạng .xlsx"* / *"file Word — chưa hỗ trợ"* |

Hoá đơn GTGT dạng PDF vẫn được giữ làm **hoá đơn kèm** cho PKL Yubo (PHẦN III); chỉ khi không ghép
được với PKL vải nào và không theo mẫu ITL/Inkava thì nó tự trở thành chứng từ của bộ đọc chung.

## G2. Đọc bảng trong Excel

1. **Dòng tiêu đề** = dòng có điểm cao nhất trong 60 dòng đầu, điểm = số cột nhận ra theo từ khoá:
   `PO/P.O./Cust.PO#/Order No`, `ITEM/ARTICLE/ART.-NO/MODEL/STYLE/DESCRIPTION/MATERIAL/货号/品名`,
   `COLOUR/COLOR/CLR/SHADE/颜色`, `COLOUR CODE/LOT/BATCH/DYE LOT/缸号`, `SIZE/DIMENSION/尺码`,
   `QTY/QUANTITY/Q'TY/METERS/YDS/LENGTH/TTL/M/数量`, `UNIT/UOM`, `PRICE/U/P`, `AMOUNT/VALUE/金额`,
   `SURCHARGE/MCQ`, `ROLL`, `CTN/CARTON/BOX/BALE`. Cùng điểm → lấy dòng **sau** (tiêu đề con sát dữ liệu).
   Ô tiêu đề gộp ngang chỉ tính ở ô đầu. Cột `Item`/`No.` chỉ đánh số thứ tự không coi là mã hàng.
2. Cột số lượng: loại các cột `CTN`, `Qty/CTN`, `N.W`, `G.W`, `CBM`, `PRICE`…; nếu cột này gần như
   trống mà cột kề bên có số ở hầu hết dòng (mỗi dòng = 1 thùng) → dùng cột kề. Hai cột cùng tên
   `PO No` → chọn cột có mã SAP. Đơn vị lấy từ tiêu đề (`QTY/M`, `Q'ty(Y)`, `LENGTH(YARDS)`,
   `Quantity(PRS)`) hoặc ô ngay sau số lượng (`4379 | pc`).
3. **Dòng hàng** = dòng có số lượng > 0. Ô PO/mã/màu/size/lô trống **kéo xuống** từ dòng trên.
   Ô chữ ở cột không có tiêu đề vẫn được ghép vào mô tả (Cheung Hing ghi style `Panache-PAN3ST` ở cột trống).
   Bỏ qua: dòng `TOTAL`/`合计`, dòng surcharge/bank charge/freight, dòng chỉ có số lẻ loi (tổng phụ),
   dòng có `GROSS WEIGHT/ROLLS/CBM/BALES` mà không có PO/màu, dòng `Note:`; dừng ở `BANK/BENEFICIARY/SWIFT/AMOUNT IN WORDS`.
   Dòng cuộn chỉ gồm số (STT cuộn + mét + cân) được giữ nếu bảng có cột ROLL/LOT.
4. Số: `3.386,30` → 3386.3 · `1,673.0` → 1673 · `632,50` → 632.5 · `7.606` (file Việt) → 7606.
   Ô công thức cùng dòng (`=E54*F54`, `=F54`) được **tính lại** từ ô gốc. Giá/thành tiền ghi `USD` ở
   ô tiêu đề, số ở ô kế → lấy ô kế.
5. Số hoá đơn: nhãn `INVOICE NO / INV NO / CI NO / No. & date of invoice`, sau đó `SO No / Packing No / No.`;
   giá trị ở cùng ô (`NO:20260917`), ô bên phải, ô dưới, hoặc ô bên phải của ô dưới (`No. & date` → số + ngày).
   Loại giá trị giống nhãn (`INVOICE DATE`), giống mã PO SAP, có dấu phẩy, bắt đầu bằng `TEL/FAX`.
   Ngày: `7th,Agu,2026`, `SEP.01,2026`, `09/17/2026` (Mỹ → 17.09), `2026-09-22`, serial Excel.
6. Nhiều sheet: sheet hoá đơn có giá được ưu tiên (Fujian Honggang: Page 1/2 là packing, Page 3 là hoá đơn).

## G3. Đọc bảng trong PDF

1. Chữ được ghép thành dòng theo toạ độ (như PHẦN I); trang **xoay ngang** (Pioneer) được xoay lại trước.
2. **Tiêu đề bảng** tìm như Excel (ô là mẩu chữ); từ đó biết vị trí x của cột số lượng, size, màu, PO, giá.
   Không có tiêu đề đủ điểm → chấp nhận dòng ngắn chỉ có `METERS/QUANTITY/QTY`.
3. **Số lượng của một dòng** = số đứng ngay trước/sau một từ đơn vị (`309 YDS.`, `MT 632,50`,
   `1,673.0 meters`, `33 YDS`); ưu tiên số nằm trong cột số lượng; không có đơn vị thì lấy số dưới cột
   số lượng. Số có `0` đứng đầu (`03261` = mã màu) hay dài ≥ 8 chữ số (số cuộn) không phải số lượng.
   Đơn vị `KG` bị bỏ khi chứng từ tính bằng M/YD/PCS. Giá/thành tiền = hai số cuối sau số lượng nếu `giá × SL ≈ thành tiền`.
4. **Khối**: dòng chứa mã PO SAP mở khối mới (`PO.CAP0022700 …`, `775-775 1 PO: LHT0012200`,
   `DER0025700 D-PN28035S 419.70`). Chữ của khối (dòng trước, dòng sau khi khối chỉ có 1 dòng hàng,
   chữ phía trên bảng như `Your item: MFKSJQSL0127001`) là **ngữ cảnh** để dò mã hàng/màu/Material.
   Dòng hàng đứng ngay trên dòng PO mà chưa có PO (ô PO canh giữa dọc) được kéo sang khối mới.
   Dòng chỉ có số (size + số lượng + giá) thừa hưởng màu/mô tả của dòng hàng kề trong khối.
   Ô dưới cột PO ghi mã riêng (`PT.WINNER1-0667`) → **không** lấy PO của khối (tra ScaX hoặc báo LỖI).
   Khối + ngữ cảnh đi tiếp qua dòng `Total batch` và sang trang sau (bảng cuộn dài nhiều trang).
5. Bỏ qua dòng: `TOTAL…`, `N.W/G.W/CBM/WEIGHT`, `TARIFF/ORIGIN`, `DIFETTO/FAULT`, `DAYS/PAYMENT/REMARK/SHIPPING MARK`, bank.
6. Số hoá đơn: `INVOICE NO … 28493`, `Invoice: LHT-S-INV-2609/00159`, `Invoice Number 00268944`,
   `NR.DOCUMENTO` (giá trị ở dòng dưới, cùng cột x), `INVOICE NO.  DATE` / `CT-26-314T  AUGUST 19, 2026`
   (giá trị dưới nhãn). Không có nhãn → tên file (`MF2615049.PDF`, phải xuất hiện trong chữ file) hoặc
   tên thư mục (`invoice 100972 - …`), ghi rõ *"số HĐ lấy từ tên file/thư mục"*. Ngày: `24-Sep-26`,
   `22/07/26`, `AUGUST 19, 2026`, `dated Septenber 04th, 2026` (lỗi chính tả tháng vẫn hiểu).
7. Chỉ có packing list (hoá đơn là bản scan — Brugnoli): các dòng cuộn cùng PO + Material + màu + size
   được **gộp** thành một dòng; số hoá đơn lấy từ tên thư mục.

## G4. Hoá đơn GTGT Việt Nam không theo mẫu ITL (Hoa Nghiêm, Freetex…)

Dòng hàng = dòng bắt đầu bằng STT, có đơn vị (`M`, `CÁI`, `PCS`, `ĐÔI`, `KG`…) và ≥ 2 số sau đó:
số lượng, đơn giá, thành tiền (`1  M  7.606  1.632  12.412.992`). Mô tả nằm ở dòng kề trên/dưới
(tối đa 3 dòng, nhưng dòng cách 2–3 dòng mà sát dòng STT khác thì thuộc mặt hàng kia). Ký hiệu + số +
ngày + tổng tiền đọc như ITL. Mã Material SAP ghi trong mô tả (`AELATMFC0008019 - PO số FGV0000600`)
được dùng thẳng (G5.1). Mã hàng bị xuống dòng (`YN6044` / `8/3`) vẫn nhận ra vì so sau khi bỏ khoảng trắng.

## G5. Tìm đúng dòng inbound — thứ tự ưu tiên

1. **Mã Material SAP** có trên dòng chứng từ (Stretchline, Pioneer, Freetex, Brugnoli) → lấy thẳng
   dòng inbound có mã đó, kể cả khi PO ghi khác. Mã chỉ xuất hiện ở dòng mô tả chung (Chain Guan ghi 3
   mã trên một dòng) → không dùng.
2. **PO**: mã SAP trên chứng từ (`[A-Z]{3}\d{7}` hoặc `[A-Z]{2}\d{8}` như `CH10034200`; chấp nhận
   `PO.CAP0022700`, `PO: LHT0012200`, `P/O No: WIN0002500`). Chứng từ **không ghi PO** (Carvico, Hing Yip)
   hoặc ghi mã riêng (`FUJIANBAI1-2610`, `202608/A059/1`) mà inbound chỉ có **một** PO → dùng PO đó (ghi chú).
   Không ghi PO mà inbound nhiều PO → dò trên toàn bộ inbound. Dòng không ghi PO trong khi các dòng khác
   có → không tự gán.
3. **Mã hàng**: như vải (article ⊂ Material/Description/Spec/Supplier Ref) **hoặc ngược lại**: Supplier Ref /
   đầu Material Description của inbound (bỏ đuôi `Solid/Fab/Ela/Wire/Tape…`, ≥ 4 ký tự có số) nằm trong
   chữ chứng từ (`N.295/207/73`, `SW1235`, `RLI17042A01S3`, `232216`).
4. **Màu**: thang điểm của vải (PHẦN II) × 3, cộng +2 khi mã trong *Specification* (`PAN3ST`, `7283`)
   hoặc *Lapdip* (`LF610143B`, ≥ 5 ký tự) có trên chứng từ, +1 khi đơn giá bằng, +3 khi khớp Material.
5. **Size**: cột size, hoặc size trong mô tả (`36.9CM` ↔ `0369` ↔ `0309-30.9CM`, `75B`, `12DD`, `Bra cup M`).
   Có size mà PO không có size đó → **THIẾU DÒNG** (ghi các size PO có). Nhiều dòng cùng điểm → tách
   bằng số lượng như cũ.
6. Nhiều dòng cùng điểm, **khác Material** (các size của một mã): tổng còn nhận của chúng đúng bằng
   số chứng từ → điền từng dòng, trạng thái **KHỚP (chia theo size)**; không bằng → **CẦN KIỂM TAY** và
   **không điền gì** (v11 bỏ việc tự chia FIFO trong trường hợp này — FIFO chỉ còn cho cùng Material/nhiều PO của Yubo).
7. Chứng từ không ghi đơn vị → coi như đơn vị inbound (ghi chú). Chứng từ không có cột giá/thành tiền
   (packing list, Pioneer) → không kiểm giá trị, không báo lệch tổng tiền.

## G6. Packing list rời và hoá đơn ghi gộp

- Packing list rời (Excel/PDF, một hay nhiều file) gắn vào chứng từ chung theo điểm: cùng thư mục +6,
  tên file/số có số hoá đơn +3, mỗi PO trùng +1, trùng mã hàng/màu +2, cùng chủ hàng +1, chỉ có một
  cặp +1. Không có hoá đơn (scan) → packing list tự làm chứng từ.
- Ghép nhóm packing list với dòng chứng từ **thận trọng**: nhóm phải cộng đủ ≥ 3 điểm từ màu (+3/+2),
  mã hàng (+2, sai mã −3), size (+2, sai size −6), lô (bằng đúng +2, khác −4), PO (khác → loại).
  Nhiều dòng hoá đơn cùng trỏ về một nhóm (DJIC 6 + 106 ↔ 112) → so **tổng** của các dòng đó.
- Packing list đọc từ **PDF** chỉ để tham khảo: lệch thì ghi chú "chỉ để tham khảo", **không** hạ trạng thái
  (vì khó tách cuộn/lô/tổng phụ chính xác trong PDF).
- Hoá đơn ghi gộp theo mã hàng (SunPo: `IF-8307S 3105 pairs`) còn packing list ghi từng PO + size + màu:
  nếu tổng packing list của mã bằng tổng hoá đơn của mã đó → **tách** dòng hoá đơn theo packing list
  (giữ đơn giá nếu các dòng cùng giá), ghi chú *"tách theo packing list"*. Dòng hoá đơn đã có size/PO thì không tách.

## G7. Chọn file inbound cho chứng từ chung

Điểm như vải (PO trùng ×6, cùng thư mục +2, tên file +3, ngày gần +2.5/+1) cộng thêm +2 khi
*Partner Name* trong inbound bắt đầu bằng tên chủ hàng đọc từ chứng từ (Carvico không ghi PO), +0.5 khi
chỉ có một inbound và một chứng từ.

## G8. Những gì bộ đọc chung **không** làm

- OCR chỉ là phương án dự phòng (G9): số liệu từ bản scan luôn gắn nhãn OCR và phải đối chiếu bản gốc.
- Không đọc file Word `.doc` (Freetex PKL).
- Không đoán nhóm khi ô PO/mã canh giữa theo chiều dọc mà nhóm có > 3 dòng (Dongguan Uwork: dòng
  `12 40` nằm giữa hai mã) — dòng sai sẽ lộ ra dưới dạng VƯỢT DUNG SAI/THIẾU DÒNG để kiểm tay.
- Không tự chia size khi tổng không khớp (Cheung Hing nhãn `Evangeline-11434 58 DZ` cho 7 size).
- Packing list có thùng trộn size (Yibei thùng 24: 9 M + 170 L) → báo LỆCH PKL để kiểm tay.

## G9. PDF dạng ảnh (scan) — OCR (từ v11.1, 07.10.2026)

PDF không có lớp chữ (dưới 40 ký tự trích được) được coi là bản scan. Nếu ô **OCR** (cạnh ô kéo–thả)
đang bật, công cụ xử lý như sau; nếu tắt, file được báo "PDF dạng ảnh — đã tắt OCR" và bỏ qua.

1. **Tải bộ OCR khi cần.** Lần đầu gặp bản scan, trình duyệt tải tesseract.js (bộ nhận dạng ~4 MB + dữ liệu
   ngôn ngữ Anh + Việt ~4,5 MB) từ CDN jsDelivr; cần mạng ở lần này, các lần sau trình duyệt dùng
   bản đã lưu. Không tải được → file báo "OCR lỗi … cần mạng để tải bộ OCR". Bộ OCR **không** nhúng
   vào `index.html` để giữ file ~1 MB nén.
2. **Vẽ từng trang** bằng pdf.js ở độ phóng 3× (≈216 dpi) rồi nhận dạng; mỗi từ nhận được kèm toạ
   độ, được đổi về cùng hệ toạ độ như PDF có chữ, nên các luật G3 (tiêu đề cột, số lượng cạnh đơn vị,
   khối theo PO…) dùng lại nguyên vẹn.
3. **Sửa lỗi OCR hay gặp** trước khi dò: `O`→`0` và `I`/`l`→`1` trong các ô toàn số hoặc mã PO
   (`PDD00O34OO` → `PDD0003400`), bỏ ký tự `|` của đường kẻ bảng, tách từ dính như `141PAIRS` →
   `141` + `PAIRS`. Không sửa gì bên trong chữ (tên màu, mã hàng).
4. **Luôn đi qua bộ đọc chung** (PHẦN IV), không bao giờ đi vào mẫu packing list phụ liệu (mẫu đó cần
   chữ chính xác từng ký tự). Hoá đơn GTGT scan chỉ đọc được phần đầu (số, ngày) được ghép với
   chứng từ cùng thư mục theo G7/Y rồi lấy **ngày** từ đó (Paddies: ngày HĐ GTGT 11.09 thay cho ngày
   commercial invoice 10.09); số HĐ giữ theo ô "VAT Invoice#" trên chứng từ nếu có, vì OCR dễ đọc
   thiếu ký hiệu.
5. **Bản scan trùng với file Excel/PDF gốc** (SunPo gửi cả CI.xlsx lẫn CI scan): cùng thư mục và trùng
   số hoá đơn hoặc tổng số lượng lệch < 0,5 % → bản scan bị bỏ, chỉ giữ bản gốc. Nếu bản gốc chỉ là
   packing list (Brugnoli: PL có chữ + hoá đơn scan) thì giữ dòng hàng theo packing list, lấy số và
   ngày hoá đơn từ bản scan (`FATTURA N. 100972`), ghi chú "số hoá đơn lấy từ bản scan (OCR)".
6. **Không tự điền khi không chắc.** OCR không nhận ra bảng hàng (Vanessa: con dấu đè lên cột size/số
   lượng) → file báo "OCR đọc được chữ nhưng không nhận ra bảng hàng" kèm số HĐ nếu đọc được, không đưa
   vào đối chiếu. Dòng có số lượng nhưng không khớp đơn vị/tổng vẫn ra CẦN KIỂM TAY như thường.
7. **Gắn nhãn.** Hoá đơn có bất kỳ số liệu nào từ OCR được đánh dấu **OCR** trong báo cáo, kèm cảnh báo
   đỏ "Chứng từ là bản scan, đọc bằng OCR — kiểm tra kỹ số liệu với bản gốc trước khi import".

Kết quả kiểm thử: Paddies 5/5 dòng đúng số người điền (14 s), Prestige 1/1, Brugnoli 1/1 (số HĐ
100972, ngày 25.09), SunPo giống hệt khi chỉ có file Excel; Vanessa báo nhập tay.

## G10. Excel 97-2003 (`.xls`) — tự chuyển sang `.xlsx` (từ v11.2, 07.10.2026)

ExcelJS (thư viện đọc Excel của công cụ) chỉ đọc định dạng `.xlsx`. File `.xls` (định dạng nhị phân
BIFF của Excel 97-2003, Vinity/Vista Tex gửi `INVOICE.xls`) được xử lý như sau:

1. Thư viện SheetJS (bản core, nhúng sẵn trong `index.html`, chỉ nạp khi gặp file `.xls`) đọc file và
   ghi lại thành `.xlsx` **trong bộ nhớ trình duyệt** — không tạo file, không cần Excel, chạy offline.
   Giữ nguyên giá trị ô, ô gộp, ngày tháng; mất định dạng màu/khung (không cần cho việc đọc).
2. Bản `.xlsx` này đi tiếp đúng luồng của mọi file Excel khác (mẫu riêng → packing list theo PO →
   inbound → bộ đọc chung), nên hoá đơn, packing list hay cả file inbound dạng `.xls` đều dùng được.
3. Dòng thông báo dưới ô kéo–thả ghi `<tên file>: Excel 97-2003 — đã tự chuyển sang .xlsx để đọc`.
   File `.xls` hỏng hoặc không phải Excel thật (một số phần mềm xuất HTML rồi đặt đuôi `.xls` — SheetJS
   vẫn đọc được loại này) → báo "không chuyển được" kèm lý do, cần mở bằng Excel rồi *Lưu dưới dạng .xlsx*.

Cùng v11.2, bộ đọc chung Excel (G2) nhận thêm kiểu **dòng phụ ở DƯỚI**: bảng không có cột PO, màu và
PO ghi ở dòng ngay dưới dòng hàng (Vinity: `PADDING :FNJ08WHN1C236 /WIDHT 36"  YDS 236` rồi dòng
`COL.BEIGE /PO NO.VTC0000100`). Nhận ra khi dòng đầu tiên có mã PO SAP nằm **sau** dòng hàng đầu tiên;
khi đó dòng phụ được gán ngược cho dòng hàng phía trên (PO, màu — bỏ tiền tố `COL.` và đoạn `/PO NO.…`,
mã Material nếu có) và **không** kéo xuống dòng hàng kế tiếp. Các bảng kiểu cũ (PO/màu ghi ở dòng
trên hoặc có cột riêng) không đổi. Kết quả Vinity: 2/2 dòng khớp PO VTC0000100 BEIGE 236 / NAVY 127 YDS,
tổng 2.178 USD đúng hoá đơn.

## Thay đổi của v11.3 (07.10.2026) — PKL Yubo mẫu mới không có ô "HD:"

- PKL `PKL_SCAVI_6.10.xlsx` (10.2026) không còn ô `HD:` / `Ngày xuất HD:`; ngày ghi ở dòng
  `Ngày 6 tháng 10 Năm 2026` phía trên bảng. `parseDateCell` hiểu dạng "Ngày d tháng m năm yyyy"; reader
  Yubo lấy ngày ở các dòng trên tiêu đề bảng khi không có ô `HD:` → ghép được với hoá đơn GTGT PDF cùng
  ngày (luật Y, +3 cùng ngày, +1 mỗi PO trùng).
- Dự phòng ghép: khi chỉ còn đúng **một** hoá đơn GTGT PDF chưa ghép và đúng **một** chứng từ chưa có số
  HĐ, lại trùng PO trong nội dung PDF → ghép dù không trùng số/ngày. Trước đó bộ này tách thành hai hoá đơn
  (PKL "chưa có số HĐ" + PDF đọc bằng bộ đọc chung) — chính là lỗi "không nhận dạng được hoá đơn".
- Trạng thái mới cho PO đã giao một phần: đợt này vượt **phần còn lại** của PO nhưng cộng dồn vẫn trong
  dung sai → `KHỚP (trong dung sai)` với ghi chú "PO … đã giao … chỉ còn … — vượt … nhưng cộng dồn còn
  trong dung sai"; trước đây báo `KHỚP (giao thiếu)` với "còn lại" âm (khó hiểu). `VƯỢT DUNG SAI` không đổi.
- Kết quả bộ 1808: 4/4 dòng khớp PO J&H0009800, tổng 630.727.350 đ đúng hoá đơn, INB_1C26TYY-00001808.

## Thay đổi của v11.4 (08.10.2026) — packing list Inkava tự soạn / nhiều sheet

- Nhận diện packing list theo dòng tiêu đề, PO lấy từ ô trơn hoặc tên file (I2); đọc mọi sheet và chọn
  sheet thực giao (I2b); hai phương án cho dòng lọc ẩn (I2c); mã gốc 12 ký tự + chia hai lượt (I3).
- Kết quả HĐ `1C26TKV#00000636` (3 PO, 3 file packing list): 10/10 dòng `KHỚP`, 16.122.685 đ đúng hóa đơn;
  535 dòng inbound có `Invoice Quantity` = `Delivered Qty`. Trước đó: 3 KHỚP · 3 LỆCH SL · 4 CHƯA ĐIỀN SL HĐ
  + một "hóa đơn" ảo tên `Material Code`.

## Thay đổi của v11.5 (08.10.2026) — hàng FOC của Yubo

- Dòng không ghi thành tiền (FOC) vẫn tính vào số lượng nhưng không tính tiền khi so thành tiền (Y9).
- Kết quả `Test nhap inb - 8Oct` (14 dòng, 5 PO): tổng 1.199.162.787 đ khớp PO (lệch 0,5 đ làm tròn);
  13 dòng khớp, 1 dòng `VƯỢT DUNG SAI` thật — `MFKNRBSL0144 · GLH FUSHIA` 158 kg trong khi hai PO
  `J&H0009000` + `J&H0009700` chỉ còn nhận 16,868 + 136,838 = 153,706 kg (thừa 4,294).

## T. Thiên Gia — hóa đơn GTGT PDF + packing list PDF (từ v11.6, 08.10.2026)

Chủ hàng **trimming** (in bao bì: tag, sticker, hanger). Inbound PO dạng `TGB0052700`, mã SAP `PHTGPAZZ…`,
`PSTIPASL…`, `PHGRPAPR…`. Cùng luồng với ITL/Inkava (hàm `analyze`), không qua bộ đọc chung.

**T1. Nhận diện.** Hóa đơn: PDF HĐ GTGT có chữ `THIÊN GIA` (người bán) → đọc dòng hàng dạng C. Packing list: PDF có
`THIÊN GIA`, **không** có chữ "HÓA ĐƠN GIÁ TRỊ GIA TĂNG", có dòng tiêu đề `PO … TÊN HÀNG … Quantity` → kind `pklx`
(như packing list Excel Inkava), một file chứa **nhiều PO**. Bản OCR không đi nhánh này.

**T2. Số hóa đơn.** `Mẫu số - Ký hiệu (Serial No.): 1C26TTG` + `Số (Invoice No.): 00000357` → `1C26TTG#00000357`.
Sửa chung: nhãn `Invoice No.` được thử trước nhãn `No.)` và số phải đứng riêng (`\b`) — trước đây lấy nhầm chữ số
`1` đầu ký hiệu `1C26TTG` ở dòng "(Serial No.) : 1C26TTG" thành số hóa đơn `00000001`.

**T3. Dòng hóa đơn — dạng C.**
```
2 TAG PAPER (L100xW70MM) PO TGB0052700 PC 3.270 330 1.079.100
HANGER PAPER (L23.8xW14.8CM) PO          ← mô tả xuống dòng
12 PC 2.759 2.610 7.200.990              ← dòng số lượng
TGB0055600                               ← PO rơi xuống dòng sau
```
> Dòng số lượng = `[STT] mô tả ĐVT SL đơn_giá thành_tiền` (ĐVT: ROL/PC/PCS/CÁI/CUỘN/SET/BỘ/KG/M/TỜ, số kiểu VN
> `3.270`). Mô tả xuống dòng lấy từ tối đa 2 dòng ngay trên; dòng chỉ có mã PO ngay dưới gán cho dòng vừa đọc.
> **Mã hàng = kích thước** `L…xW…(MM|CM)`; dò inbound đúng chuỗi đó (không sinh biến thể kiểu `L100` để khỏi
> lẫn `L100xW70` với `L100xW35`).

**T4. Cùng PO, trùng kích thước → tách bằng đơn giá.** PO `TGB0054400` có hai mặt hàng `L100xW35MM`:
`PHTGPAZZ1331` giá 270 và `PHTGPAZZ1058002` giá 365; hóa đơn ghi hai dòng 139 × 270 và 70 × 365 → mỗi dòng giữ
các dòng inbound có `Gross Price` = đơn giá hóa đơn (chỉ khi lọc ra được ít hơn). Ghi chú "đã tách bằng đơn giá".

**T5. Packing list → Invoice Quantity từng dòng.** Dòng packing list:
`THIEN GIA-TGB0052700 Tag Paper (L100xW70mm) 71423.01 pcs 1,000 1bich# H4 10 00357` → PO · kích thước · mã code ·
SL (số kiểu Anh `1,000`). Với mỗi dòng hóa đơn lấy các dòng packing list **cùng PO + cùng kích thước** (so theo mm:
`L23.8xW14.8cm` = `L238xW148MM`; không ghi đơn vị coi là mm), rồi:

> - mỗi dòng inbound nhận tổng các dòng packing list có **mã code** trùng mã trong `Specification`/`Description`
>   — so theo **giá trị số** vì packing list hay rơi số 0 cuối (`71035.1` = `code 71035.10 - W.26`);
> - dòng packing list không có mã code (sticker, hanger `Yellow`) chỉ gán khi còn đúng **một** dòng inbound chưa có số;
> - dòng inbound không có trong packing list (`71360.02` chưa giao) không điền → bị loại khỏi file import;
> - giao một phần vẫn đúng: `70999.08` PO 6.674, packing list 4.800 + 1.200 = **6.000**.

**T6. Không có packing list.** Hóa đơn gộp nhiều mã code (vd 7.084 = 3.691 + 3.393) mà inbound còn mã chưa giao →
tổng `Invoice Quantity` ≠ hóa đơn → `LỆCH SL` kèm nhắc "thả kèm packing list PDF của Thiên Gia".

**Dữ liệu thật** (HĐ `1C26TTG#00000357`, 12 dòng, 6 PO): 11 `KHỚP`, 1 `THIẾU DÒNG` thật — PO `TGB0053200`
(`TAG L76xW73MM` 256 × 150 = 38.400 đ) không có trong file inbound. Tiền hàng 29.532.870 = 29.494.470 (inbound) +
38.400. File INB 17 dòng, `70999.08` = 6.000.

## G11. Word 97-2003 (`.doc`) — đọc ngay trong trình duyệt (từ v11.7, 08.10.2026)

- **Lấy chữ:** mở file bằng bộ đọc CFB của SheetJS (đã nhúng cho `.xls`), đọc FIB của luồng `WordDocument`
  (`fcClx`/`lcbClx` ở 0x1A2/0x1A6, bit `fWhichTblStm` chọn `0Table`/`1Table`), duyệt bảng piece: piece nén = 1 byte
  windows-1252, không nén = UTF-16LE. Trường (field) giữ phần kết quả; ô bảng → khoảng trắng; ngắt trang `\x0c` → trang mới.
  File có mật khẩu / không có chữ → báo "file Word — không đọc được (lý do)". `.docx` chưa hỗ trợ.
- **Thành "trang PDF" giả:** mỗi cụm chữ cách nhau ≥ 2 khoảng trắng là một ô, toạ độ x = số cột ký tự → đưa vào đúng bộ đọc
  PDF chung (G3), nên mọi luật G3–G7 áp dụng như với PDF.
- **Chữ dàn cột cố định** (Chain Guan): số dính đơn vị/tiền tệ được tách (`1,048YDS` → `1,048 YDS`, `USD1.10` → `USD 1.10`);
  dòng chỉ có số + đơn vị/tiền tệ nằm ngay dưới đường kẻ `--------` được đánh dấu **TOTAL** (dòng cộng không ghi chữ TOTAL —
  trước đó `6,618YDS USD6,783.47` bị đọc thành một mặt hàng và báo `VƯỢT DUNG SAI` oan).
- **Packing list chữ dàn cột:** `P/O NO:KNE0000500` → `#634 RIO` (màu) → `LOT NO.1-3` → từng cây `PR18 150YDS 19.70KGS …`
  → nhóm theo **PO + màu + lô**, số cây giữ nguyên tên cuộn; dòng cộng (đã đánh dấu TOTAL) bỏ qua. Không còn "chỉ tham khảo"
  như packing list PDF của bộ đọc chung vì cấu trúc rõ ràng.
- **Dữ liệu thật** (Chain Guan `CG-261008`, 3 PO KNE0000500/700/800, YD, USD): 6/6 dòng `KHỚP`, packing list khớp từng màu
  (1.048 · 111 · 1.193 · 1.982 · 1.982 · 302), tổng USD 6.783,47 = PO.

## G12. Chủ hàng chưa được huấn luyện → đề nghị liên hệ (từ v11.7, 08.10.2026)

- **Danh sách** `TRAINED_SUPPLIERS` (đầu `src/app-all.js`): 25 mẫu riêng (ITL, Inkava, Thiên Gia, Techwork, New Style – BLAO,
  Hengyu, Yubo, Capital Tricot, Carvico, Suzhou Celeb, Cheung Hing, Chuangjie, Yibei, Luen Hing, Hoa Nghiêm, Best Pacific PDF,
  Inkava gia công, Inkava PO SAP, Fujian Unitex, Kiyohara, B&B Apparel, Pioneer Elastic, Vanessa, Mainetti, Avery Dennison) + các chủ hàng đã chạy
  thử bằng bộ đọc chung ( Chuangjie, Derun, DJIC,
  Uwork, Freetex, Baikai, Honggang, Hing Yip, Hoa Nghiêm, Best Pacific, Junye, Luen Hing, Pioneer, PT Winner, S&M, Seamless,
  Stretchline, SunPo, Yibei, Brugnoli, AIM High, Chain Guan, Paddies, Prestige, Vinity). So khớp sau khi bỏ dấu tiếng Việt,
  không phân biệt hoa/thường. **Không** dùng chữ "BLAO"/"SCAVI" làm dấu hiệu vì đó là tên người mua.
- **Cách xét:** chứng từ vải mẫu riêng → đã huấn luyện. Còn lại: tên người bán (30 dòng đầu chứng từ / tên chủ hàng bộ đọc chung
  nhận ra) **hoặc** `Partner Name` của file inbound khớp một mục trong danh sách → đã huấn luyện. Từ v11.10 Partner Name chỉ lấy ở
  **các dòng inbound thuộc PO của hóa đơn** (`partnerByPo`); chứng từ không ghi PO thì xét toàn file, và nếu file có **nhiều** Partner
  Name khác nhau thì không kết luận từ inbound (tránh file SAP xuất chung làm tắt cảnh báo của chủ hàng mới).
- **Hiển thị:** tính ngay khi ghép bộ (`buildGroups` → `g.supName / g.supTrained / g.supKind`), bảng hóa đơn có cột **Chủ hàng**
  (tên + `mẫu riêng` / `bộ đọc chung`, hoặc nhãn đỏ *chưa huấn luyện*), dòng đếm ghi số chủ hàng chưa huấn luyện; `run()` dùng lại.
  Tên người bán của bộ đọc chung được cắt ở ` * ` / sau hậu tố công ty (`Carvico S.p.A. * Sede legale…` → `Carvico S.p.A.`).
- **Khi chưa huấn luyện:** vẫn xử lý bằng bộ đọc chung (không chặn), nhưng nhãn đỏ *chủ hàng mới — chưa huấn luyện* + khung nhắc
  trên thẻ hóa đơn (thẻ tự mở dù mọi dòng khớp), dòng đỏ trong nhật ký, cột Kết luận của báo cáo tổng hợp ghi
  "CHỦ HÀNG MỚI (tên) — liên hệ …". Lời nhắc: kiểm tra kỹ trước khi import và liên hệ người phụ trách (`CONTACT`) kèm bộ chứng từ.
- File **không nhận diện được** / Word không đọc được / scan không ra bảng → dòng nhận diện thêm "Nếu đây là chứng từ của chủ hàng
  mới, vui lòng liên hệ …".
- Bổ sung chủ hàng sau khi huấn luyện: thêm một dòng `['Tên', /TỪ KHÓA/]` vào `TRAINED_SUPPLIERS`.

## Thay đổi của v11.8 (09.10.2026) — thả file thành nhiều lượt

- **Lỗi:** thả HĐ GTGT PDF trước rồi thả file PKL + inbound sau → lượt 2 lỗi ngầm `Cannot read properties of undefined
  (reading 'inv')`, màn hình giữ kết quả lượt 1 (HĐ Yubo `1C26TYY#00001827` đứng một mình, "bộ đọc chung", 0 inbound).
  Nguyên nhân: lần ghép trước đổi hẳn loại file (HĐ GTGT / packing list rời → `fab`) và sửa thẳng vào dữ liệu trong CACHE.
- **Sửa:** mỗi lần ghép bộ làm lại từ loại **gốc** của từng file (`origKind`), xoá kết quả ghép cũ; chứng từ đọc từ CACHE được
  **sao chép** trước khi ghép (không cộng đôi nhóm lô packing list, không mang số HĐ của lần trước).
- File thả vào khi công cụ **đang nhận diện / đang chạy** trước đây bị bỏ qua không báo → nay **xếp hàng** ("… file vừa thả sẽ
  được thêm ngay sau khi xong, không cần thả lại") và tự xử lý khi lượt trước xong.
- HĐ GTGT của **J&H Yubo đứng một mình** (chưa có file PKL Excel) → khung nhắc đỏ trên thẻ + dòng nhật ký "thả thêm file PKL".
- Kiểm thử thả nhiều lượt: Yubo 1827 (PDF → PKL → inbound) 13 dòng, 1.033.861.587 khớp PO, 1 `VƯỢT DUNG SAI` thật
  (GLH FUSHIA 158 kg > 153,706); Chain Guan và Thiên Gia thả 2 lượt cho kết quả y như thả một lần.

## C. Capital Tricot — hóa đơn + packing list PDF theo kiện (từ v11.9, 09.10.2026)

Chủ hàng vải Thái Lan. Trước v11.9 chứng từ đi qua bộ đọc chung: 8/8 dòng vẫn điền đúng inbound (dò theo PO + chữ trong mô tả)
nhưng packing list đọc **lệch** (209 thay vì 309, 100 thay vì 515…) vì mỗi dòng cây mang một mẩu khác nhau của cột
"Design No." (design / `PO.` / `L/D`) nên bị tách thành nhiều nhóm rời. Nay có mẫu riêng (`readCapital` trong `src/fab.js`,
`profile: 'CAPITAL'`), nhận ra theo chữ `CAPITAL TRICOT` + `INVOICE` trong PDF có lớp chữ (bản scan OCR vẫn đi bộ đọc chung).

**C1. Hóa đơn (trang đầu, trước chữ PACKING LIST).** Dòng hàng khớp mẫu
`[PO.<mã PO>] <mô tả> <SL> YDS. <đơn giá> USD/YD USD <thành tiền>`:
- `PO.CAP0022700` đứng đầu dòng; dòng kế tiếp không ghi PO thì **lấy PO của dòng trên** (một PO nhiều design).
- Mô tả tách tại `Usable width` / `(44GSM)`: phần trước = **design** (`N.295/207/73`, `N.295L W SOFT`, `N.295L`), phần sau dấu
  `(…GSM)` = **màu + mã L/D** (`MISTY ROSE 131/24I`, `CAMEO ROSE 1118/25A`): mã L/D là cụm `số/số[chữ]` cuối, còn lại là màu.
- `TOTAL 3,297 YDS. USD 7,353.04` → tổng số lượng và tổng tiền để so với inbound.
- Số/ngày hóa đơn: dòng ngay dưới `INVOICE NO. DATE` → `CT-26-314T` + `AUGUST 19, 2026` → `19.08.2026`. Invoice Number ghi
  vào SAP đúng chữ `CT-26-314T` (không có ký hiệu HĐ GTGT).

**C2. Dò inbound.** Dùng luật vải V4: PO + article (= design, so trong `Supplier Mat. No.` / `Material Description`:
`N.295/207/73` ⊂ `N.295/207/73 Solid`; `N.295L` không nằm trong `N29520773` nên không lẫn) + màu (`Color`), L/D ↔
`Lapdip Color` (`131/24I` ↔ `LD131/24 I`) và đơn giá cộng điểm. Số lượng YD; dung sai theo V6.

**C3. Packing list theo kiện (các trang sau).** Dòng cây khớp `… <màu> <số cây> <yard> X 1 <N.W.> <G.W.>`.
- Cột "Design No." ghi **rải trên các dòng đầu của kiện**: dòng 1 `1 N.295/207/73 60"`, dòng 2 `PO.CAP0022700`, dòng 3
  `L/D 131/24I`; design có thể đứng **riêng một dòng** trước số kiện (`N.295L w soft 72"` rồi `2 MISTY ROSE 1 99.00 …`).
  → Gom hết các cây của kiện vào bộ đệm, chỉ **chốt thuộc tính khi kiện kết thúc** (dòng cộng kiện `309.00 20.81 22.22`
  hoặc `GRAND TOTAL`). Nếu chốt từng dòng thì cây số 1 bị gán PO cũ, cây số 2 chưa có L/D… (lỗi của bộ đọc chung).
- Kiện không ghi gì **kế thừa** PO / L/D / design của kiện trước (kiện 6 tiếp kiện 5 — cùng dòng hóa đơn 604 YD); kiện ghi PO
  mới nhưng không ghi design thì lấy design kiện trước (kiện 9 `PO.CAP0023400` dùng `N.295/207/73` của kiện 8); PO mới mà
  không ghi L/D thì **không** kế thừa L/D cũ. Kiện tràn sang trang sau (tiêu đề trang lặp lại) vẫn là cùng kiện.
- Khổ vải (`60"`, `72"`) bỏ khỏi design; `w soft` viết thường → `W SOFT`; `L/D1118/25 A` → `1118/25A`.
- Nhóm = PO | design | màu | L/D | **kiện**; lô báo cáo = `Kiện n`. Dòng hóa đơn mang `pklKey` = PO | design | màu | L/D
  → ghép **chính xác** với các kiện cùng khóa (không dò mờ theo màu), cộng lại để so: kiện 5 + 6 = 300 + 304 = 604 ✓.
  Lệch packing list ở Capital là lệch **thật** (`LỆCH PKL`), không còn ghi chú "chỉ để tham khảo" như PDF của bộ đọc chung.

**C4. Kiểm thử** với bộ `CT-26-314T` (19.08.2026): 6 PO `CAP0022700…CAP0023400`, 8 dòng, 9 kiện, 34 cây, 3.297 YD,
7.353,04 USD. Kết quả: 8/8 `KHỚP` / `KHỚP (trong dung sai)`, packing list khớp từng dòng, tổng tiền 7.353,04 = inbound;
file `INB_CT-26-314T_19.08.2026.xlsx` trùng 100 % (PO, Material, Invoice Quantity, Invoice Number, Invoice date) với file
inbound đã điền tay. Từ khóa nhận diện trong `TRAINED_SUPPLIERS` đổi từ `CAPITAL` (bắt nhầm "Capital Tower" trong địa chỉ)
thành `CAPITAL TRICOT`.

## R. Carvico — hóa đơn FATTURA PDF + packing list PDF rời (từ v11.10, 09.10.2026)

Chủ hàng vải Ý. Trước v11.10 đi qua bộ đọc chung: 7/7 dòng inbound vẫn điền đúng (nhờ Partner Name + màu), nhưng packing list đọc sai
hoàn toàn (nhóm theo mã cây `CM016902M`, màu dính cả phần đầu trang) và tên chủ hàng hiện là `Carvico S.p.A. * Sede legale Via Don
Pedrinelli`. Nay có mẫu riêng `readCarvico` + `readCarvicoPkl` (`src/fab.js`, `profile: 'CARVICO'`), nhận ra theo chữ `CARVICO`:
có `FATTURA` / `NR.DOCUMENTO` → hóa đơn; có `PACKING LIST` + `ORDER CONFIRM.` mà không có FATTURA → packing list rời.

**R1. Hóa đơn.** Số/ngày: dòng ngay dưới `NR.DOCUMENTO /DOCUMENT No`: `6014 00E BANK TRANSFER 90 DAYS 28493 22/07/26` → `28493`,
`22.07.2026` (Invoice Number ghi vào SAP là `28493`). Nhóm hàng mở đầu `00851853 000825 160070 SYDNEY ECO [1]` → số PKL `851853`
(bỏ 0 đầu), article `825 SYDNEY ECO` (mã bỏ 0 đầu + tên). Dòng màu: `[WIDTH 160CM G/M2 170] <MÀU> 1E <mã màu> MT <SL> <đơn giá>
<thành tiền> N1` — bỏ phần `WIDTH … G/M2 170` dính ở dòng đầu; số kiểu Ý (`3.386,30` → 3386.30); `MT` → M. **Không có PO**:
`po = ''`, `inv.hasSapPo = false`. Tổng: `TOTAL MT 7.043,80` (số lượng) và dòng bảng HS `60053700 2.144,91 2.069,31 108 38.388,73`
(tiền). Mỗi dòng mang `pklKey = <số PKL>|<article>|<mã màu bỏ 0 đầu>`.

**R2. Dò inbound.** Chọn file inbound theo Partner Name (luật G7, `supKey` = 6 ký tự đầu tên chủ hàng → `CARVIC`). Luật "chứng từ
không ghi PO → dò trên toàn bộ PO của inbound" (trước chỉ cho bộ đọc chung) nay áp dụng cho **mọi dòng không có PO**. Article
`825SYDNEYECO` ⊂ *Material Description*; màu so theo **tên** (`WONDERLAND` ↔ `WONDERLAND 03261`, `BLACK` ↔ `BLACK #9164`,
`MYSTIC BLUE` ↔ `MYSTIC BLUE # 6063`) vì mã màu trên inbound lúc bỏ 0 đầu (`#9164`) lúc giữ (`03261`); mã màu nằm trong `desc`
để cộng điểm. Hai dòng BLACK (hai PKL) cùng trỏ về một dòng inbound → `consumed` cộng dồn, Invoice Quantity = 5.295,7.

**R3. Packing list rời.** Số PKL ở dòng `851853 22/07/26 6014 00E`. Mục màu: `872470 000825 160070 SYDNEY ECO 003261 WONDERLAND`
(xác nhận đơn · article · … · mã màu · tên màu). Dòng cây: `<số cây 9 chữ số> 1E [<lô 6 chữ số>] <mã cây CM016902M> <mét> <kg> [lỗi]`
— số lô chỉ ghi ở cây đầu của lô, **giữ** cho các cây sau; tiêu đề mục lặp lại ở đầu trang mới (cùng màu, chưa gặp `Tot Rolls / colour`)
vẫn là lô đang đọc. Bỏ dòng `Mt. 48,75 Difetto/Fault`, `Tot Rolls / batch`, `Tot Rolls / colour` (dòng này đóng mục). Nhóm = số PKL |
article | mã màu | lô (`key = itemKey|lô`), `lot = Lô 741789`, đơn vị M, `soft: false`.
Gắn vào hóa đơn: packing list của mẫu riêng chỉ xét chứng từ **cùng profile**; số PKL trên hóa đơn trùng số PKL của file → +8 điểm
(ngoài cùng thư mục / tên file chứa số HĐ `PKL_851853_-_INV_28493`). Không chạy `genFromDocsRefresh` cho mẫu riêng.
Đối chiếu: `gsOf` ghép **chính xác** theo `pklKey` → BLACK 851853 = lô 742045 (25 cây, 1.686,3) + lô 905704 (27 cây, 1.700) = 3.386,3;
BLACK 852928 = lô 742573 (29 cây) = 1.909,4; lệch ở Carvico là lệch thật (`LỆCH PKL`).

**R4. Kiểm thử** bộ `28493` (22.07.2026): PO `CAR0000700`, 8 dòng hóa đơn / 7 dòng inbound, 2 PKL, 11 nhóm lô, 108 cây, 7.043,8 m,
38.388,73 USD (inbound 38.388,71 — lệch 0,02 do Carvico làm tròn từng dòng, trong sai số). 8/8 `KHỚP (giao thiếu / trong dung sai)`,
packing list khớp từng dòng, file `INB_28493_22.07.2026.xlsx` trùng 100 % với inbound buyer đã điền; chạy chung với bộ Capital
`CT-26-314T` không ảnh hưởng nhau.

## S. Suzhou Celeb — hóa đơn Excel + packing list Excel theo lô (từ v11.11, 09.10.2026)

Chủ hàng vải Trung Quốc. Trước v11.11 đi qua bộ đọc chung: 3/3 dòng điền đúng số lượng nhưng (1) hai dòng `surcharge` bị bỏ nên
tổng hóa đơn 4.603,53 ≠ tổng inbound 4.303,53; (2) packing list chỉ khớp 1/3 màu (màu có ngoặc toàn góc `（19-1664 TCX）` không dò ra);
(3) cả 3 dòng bị `VƯỢT DUNG SAI` dù PO cho phép giao vượt. Nay có mẫu riêng `readCeleb` + `readCelebPkl` (`src/fab.js`, `profile: 'CELEB'`).

**S1. Nhận diện.** Hóa đơn: Excel có `CELEB TEXTILES` + `INVOICE NO` + tiêu đề `PO NO.` / `DESCRIPTION OF GOODS` (`fabProfile`).
Packing list: Excel có `CELEB` trong 10 dòng đầu + hàng tiêu đề `Lot No. | Roll No. | PO Number` (`readCelebPkl`, kind `genpkl`,
móc trong `classify` trước packing list Inkava).

**S2. Hóa đơn.** `INVOICE NO : CELEB260807-3` → Invoice Number ghi nguyên văn. `DATE: 7th,Agu,2026` → `(\d+)(st|nd|rd|th)? , (tên tháng) , (năm)`,
tháng so theo 3 chữ đầu với bảng sửa lỗi chính tả (`AGU` → `AUG`) → `07.08.2026`. Bảng hàng: cột theo tiêu đề; đơn vị lấy từ `(Y)` dưới
QUANTITY → YD. Dòng có PO + số lượng → dòng hàng: article = mã đầu mô tả (`RC031`), màu nguyên văn (`Jet Black 19-0303`),
`pklKey = PO | RC031 | màu rút gọn`. Dòng `surcharge` (không PO, số lượng 1) → **phụ phí của dòng hàng ngay trên**: `surcharge += 150`,
`amount += 150`; `amountInclSur: true` nên thành tiền so với `SL × Gross Price + Surcharge Item` của inbound. Dòng `TOTAL`: tổng tiền
4.603,53; tổng số lượng 1.838 trừ số dòng phụ phí (2) = 1.836 để so với tổng Invoice Quantity.

**S3. Dò inbound.** Luật vải V4: PO `CEL0010900` + article `RC031` (⊂ `Supplier Ref` "RC031 Solid" / Material Description) + màu
(`Jet Black 19-0303` ↔ `JET BLACK 19-0303 TCX`: một bên là tiền tố của bên kia; `Pink-a-boo 13-2801 TCX` ↔ `PINK A BOO 13-2801 TCX`:
bằng nhau sau khi bỏ dấu).

**S4. Packing list.** Mỗi file một màu / một lô: cột `Lot No.` (0145), `Roll No.`, `PO Number`, `Color`, `Name` (RC031), `Q'ty(Y)`.
Màu rút gọn `celebColorKey`: bỏ `（）()`, bỏ `TCX`, AZ → `TRUERED191664` — khớp cả `True Red（19-1664 TCX）`, `Jet Black （19-0303 TCX）`,
`Pink-a-boo 13-2801 TCX` với màu trên hóa đơn. Nhóm = PO | article | màu | lô (`Lô 0145`), đơn vị YD, `soft: false`. Gắn vào hóa đơn
theo profile `CELEB` + trùng PO + cùng chủ hàng (R3). Đối chiếu bằng `pklKey` chính xác: 694 / 693 / 449 ✓.

**S5. PO cho phép giao vượt — cột `Unltd Overdelivery` (mới).** Inbound của bộ này: `Quantity` = `Over Tolerance Qty` (679),
`Delivered Qty` 693 (đã nhập kho), `Remain` và `Invoice Quantity` SAP xuất = −14, `Unltd Overdelivery` = `X`. Trước đây công thức
`Delivered + SL hóa đơn ≤ Over Tolerance` cho ra `VƯỢT DUNG SAI` (thừa 707) — sai, vì SAP đã nhận 693 và PO không giới hạn giao vượt.
Nay `headerIndex` đọc cột `Unltd Overdelivery`, `readInbRows` gắn `unltd = true` khi ô là `X`; trong `analyzeFab`:
`roomOf(r)` = ∞ (không tràn, không `VƯỢT DUNG SAI`), dòng `fits` khi tách ứng viên theo số lượng luôn đạt; trạng thái khi giao vượt PO
→ `KHỚP (trong dung sai)` với ghi chú "PO cho phép giao vượt không giới hạn (Unltd Overdelivery = X)". Thêm ghi chú `grDone`: khi chỉ
có một dòng inbound và `Delivered Qty` **đúng bằng** SL hóa đơn → "hàng đã nhập kho trước, chỉ cần ghi số/ngày hóa đơn" (chỉ ghi chú,
vẫn điền Invoice Quantity = SL hóa đơn vì file SAP đang để số âm).

**S6. Kiểm thử** bộ `CELEB260807-3` (07.08.2026): PO `CEL0010900`, 3 dòng, 3 PKL (12 cây, 1.836 YD), 4.603,53 USD. File inbound buyer
gửi là bản SAP xuất **chưa điền** (Invoice Quantity −14/−9/−14, không có số HĐ) nên đáp án dựng từ hóa đơn: Invoice Quantity 693 / 449 / 694,
`CELEB260807-3`, `07.08.2026` → file `INB_…` trùng 100 %; 3/3 `KHỚP (trong dung sai)`, packing list khớp từng dòng, tổng tiền
4.603,53 = inbound (kể cả phụ phí). Chạy chung với Capital + Carvico không ảnh hưởng nhau.

## H. Cheung Hing — phụ liệu, hóa đơn Excel + packing list Excel theo thùng (từ v11.12, 09.10.2026)

Chủ hàng phụ liệu Hồng Kông (hangtag, sticker, label), đi qua luồng vải (`analyzeFab`) vì chứng từ là Excel có PO SAP sẵn. Trước v11.12
bộ đọc chung đã điền đúng 26/28 dòng nhưng: packing list ghép sai mã (nhóm sticker `7283` mang mã `PAN3ST`), hai dòng `CẦN KIỂM TAY` bị
**cắt khỏi file INB** (buyer không có chỗ điền tay), và phí ngân hàng làm lệch tổng. Nay có mẫu riêng `readCheungHing` + `readCheungHingPkl`
(`src/fab.js`, `profile: 'CHEUNGHING'`): hóa đơn nhận theo `CHEUNG HING` + `INVOICE` + `UNIT PRICE` (không có `PACKING LIST`);
packing list theo `CHEUNG HING` + hàng tiêu đề `Box # … PO# … Quantity`.

**H1. Hóa đơn.** Số `NO:20260908`, ngày `Date :8/9/2026` → `parseDateCell` (ngày/tháng/năm vì 9 ≤ 12 không đảo) → `08.09.2026`; Invoice
Number ghi `20260908`. Hàng tiêu đề `Item | PO | Description | Quantity | Unit Price | Total`; cột Style = cột sau Description, cột đơn vị =
cột sau Quantity. Dòng chỉ có `HANGTAG` / `STICKER` / `LABEL` → nhóm hiện hành (đưa vào `desc`). Dòng hàng: PO dạng `CH10034200`
(`CH_PO_RE` = 2–4 chữ + 7–8 số; `poSap` giữ nguyên 8 số), `article` = phần sau `-` của Style (`chSplitStyle`), `brand` = phần trước,
đơn vị `pc`/`set`/`doz` → `PCS`/`SET`/`DZ` (bảng `UNIT_ALIAS`), `pklKey = PO | mã | đơn vị`. Dòng `BANK CHARGE` (PO = số hóa đơn, cột
Total 50) → `surchargeHeader`; dòng chỉ có cột Total → tổng hóa đơn 5.949,832; dừng ở `REMARK`. `amountInclSur: false` (xem H4).
Không so tổng số lượng (`totalQty` NaN) vì ba đơn vị khác nhau (70.116 pcs · 7.012 set · 2.712 doz).

**H2. Dò inbound.** PO + `article` ⊂ `Specification` (`PAN3ST`, `white blossom- 7283`, `SCLPST12/SCLPST_10`) hoặc `Supplier Ref`
(`PANMLR PANACHE`). **Luật chung mới — lọc theo đơn vị:** khi pool có nhiều dòng và chứng từ ghi đơn vị, chỉ giữ dòng inbound cùng
`unitKey` nếu có (Evangeline-11434: 7 dòng sticker `PC` ≠ 7 dòng nhãn `DZ`). Màu trống → điểm màu 0, đơn giá trùng +1 → `hit` = mọi dòng
cùng mã + đơn vị + giá. Một dòng → điền thẳng. Nhiều dòng khác Material (các size): `splitSize` khi Σ(PO − đã giao) = SL hóa đơn →
`KHỚP (chia theo size)`, mỗi size điền đúng số PO (`Envy-7285A` 3.217 → 69 dòng; `11435` 2.650 → 60 dòng); không bằng → `CẦN KIỂM TAY`
(`11434` sticker 390 ≠ 394, nhãn 58 ≠ 73 — packing list chỉ ghi "Label with size details", không có số theo size).

**H3. Giữ dòng CẦN KIỂM TAY trong file INB (luật chung mới).** Các dòng ứng viên của một dòng `CẦN KIỂM TAY` được đánh dấu
`r.keepHand`; `fillSapWorkbook` giữ chúng lại (trước đây bị xoá vì không `matched`), ghi sẵn `Invoice Number` / `Invoice date`, **không
đụng** `Invoice Quantity` (giữ số SAP xuất sẵn) để buyer điền tay; ghi chú của dòng nói rõ "Đã giữ n dòng … điền cho đủ q".

**H4. Phí ngân hàng ↔ Surcharge Item.** Inbound ghi 50 USD vào `Surcharge Item` của **một** dòng PO bất kỳ (CH10037500 · PAN3ST). Nếu cộng
phụ phí vào thành tiền dòng (`amountInclSur: true`) thì dòng đó bị `LỆCH GIÁ TRỊ` lệch đúng 50. Vì vậy mẫu Cheung Hing dùng
`amountInclSur: false` (thành tiền dòng = SL × đơn giá) và so phụ phí ở **mức tổng**: `VAL.surInb` = Σ `Surcharge Item` của các dòng đã
ghép, `VAL.surMatch` khi bằng `surchargeHeader`; sheet hóa đơn in dòng "Phụ phí ghi trong inbound (cột Surcharge Item) 50 — khớp phụ phí
dòng riêng trên hóa đơn" (khác thì ⚠).

**H5. Packing list.** `Box # | PO# | Description | Style | mã | Item | Quantity | đơn vị`: thùng / PO / mô tả / style ghi một lần rồi kế thừa
(dòng 36 `7285A STICKER 3217 pc` chỉ có mã → PO + mô tả của dòng trên); bỏ dòng chỉ có số (cộng nhóm `70116`, `7012`, `2712`), dừng ở
`REMARK`. Nhóm = PO | mã | đơn vị | thùng (`Thùng 4` chứa cuối PO CH10035000 + đầu CH10036100). Ghép hóa đơn ↔ packing list theo
`pklKey` chính xác; `SCLPST12/ SCLPST-10` ↔ `SCLPST12/SCLPST_10` bằng nhau sau AZ.

**H6. Kiểm thử** bộ `20260908` (08.09.2026): 18 PO `CH100342…CH100402`, 28 dòng hóa đơn, 233 dòng inbound, packing list 38 nhóm thùng.
Kết quả: 26/28 `KHỚP` / `KHỚP (chia theo size)`, 2 `CẦN KIỂM TAY`; file `INB_20260908_08.09.2026.xlsx` đủ 233 dòng, 219 dòng Invoice
Quantity trùng 100 % với file buyer đã điền, 14 dòng còn lại để trống chờ điền tay (buyer đã điền 10/7/11/12/6/6/6 và 32/95/106/55/38/32/32
— không suy ra được từ chứng từ); phụ phí 50 khớp Surcharge Item; chạy chung với Capital, Carvico, Celeb không ảnh hưởng nhau.

## L. Lô huấn luyện 07.10.2026 — 32 bộ / 28 chủ hàng (v11.13, 09.10.2026)

Cách làm: giải nén thư mục buyer gửi, chạy từng thư mục con qua công cụ (trình duyệt không giao diện), so file `INB_…` với inbound đã
điền theo khóa PO + Material + Size + Spec; inbound không có `Invoice Number` coi là bản SAP xuất thô (không có đáp án, chỉ xét tính
hợp lý); thư mục có inbound của hóa đơn khác (Hing Yip SO260717028, Bemis trong thư mục Luen Hing) thì chỉ so các dòng cùng số HĐ.
Lượt 1 (v11.12): 13/32 trùng 100 %. Lượt 2 (v11.13): **20/32**, 9 bộ inbound thô hợp lý, 3 bộ vướng dữ liệu.

**L1. Luật chung mới trong `analyzeFab`.**
- `roomRaw(r)` = chỗ còn nhận của một dòng inbound; `grRow`: dòng duy nhất mà `Delivered Qty` đúng bằng SL hóa đơn → lô này đã nhập kho
  trước khi đối chiếu, khi tính chỗ còn nhận (`roomOf`, `room`, `delivEff`) trừ lô này ra. Derun (419,7 / 97,84 / 579,71 / 709,12 đều =
  Delivered) và AIM High (3792 = Delivered) hết báo `VƯỢT DUNG SAI` sai; ghi chú "hàng đã nhập kho trước".
- Đổi dòng theo số lượng: `hit` chỉ có một dòng cùng màu nhưng `roomRaw < q` (sẽ vượt dung sai), trong khi có đúng một dòng khác cùng
  `Supplier Ref` (hoặc cùng mã) + cùng size có `Quantity` đúng bằng q và còn chỗ → dùng dòng đó, `pickedByQty`, ghi chú kiểm lại màu.
  Dongguan Uwork: hóa đơn in màu "BLACK" ở giữa khối 3 dòng size nên dòng "12 · 40" bị gán màu PALE NUDE; nay vào đúng dòng BLACK 40.
- `onePoByArtColor()`: PO hệ cũ không tra được (`PT.WINNER1-0667`, không có file PO SCAF-SCAX) hoặc dòng không ghi PO khi các dòng
  khác có → dò mã (artHit / refHit) + màu (≥ 3) + còn chỗ trên mọi dòng inbound, **ưu tiên PO không xuất hiện trên hóa đơn**, chỉ nhận
  khi còn đúng một PO. PT Winner 115: dòng 392 m BLACK → WIN0002700 (đã giao 3.305,5 / 3.697).
- `supplierCheck`: tên hiển thị = Partner Name của inbound theo PO của hóa đơn → tên mẫu riêng → tên đọc từ chứng từ (hết hiện địa chỉ
  Scavi "No 14, 19A Street…" hay chữ Hoa). `TRAINED_SUPPLIERS`: `PT Winner` dùng `/WINNER/` (bắt `WINNERSUMBIRI`).
- `gen.js pdfInvNo`: thêm mẫu `INVOICE NO. E 26162` (chữ + khoảng trắng + số) cho bản scan Prestige/TPCS.

**L2. Mẫu riêng mới (`src/fab.js`).**
- **Chuangjie** (`readChuangjie`, `profile: 'CHUANGJIE'`): trước bị `fabProfile` nhận nhầm là Techwork (cùng `QTY/M` + `SURCHARGE` +
  sheet `Packing List`) → nay kiểm `CHUANGJIE` trước. Sheet Invoice: PO / mô tả / ITEM chỉ ở dòng đầu nhóm (kế thừa), màu
  `LAVENDERICE-TL229887-F` tách tên màu + lapdip (`_x0002_` → khoảng trắng), dòng `Surcharge of Additional Qty …` → `surchargeHeader`
  (SAP ghi 130 vào Surcharge Item của một dòng; hóa đơn có 2 × 130 → báo ⚠ khác phụ phí), `amountInclSur: false`. Packing list dùng
  `techworkPkl()` (tách từ readTechwork, dùng chung).
- **Yibei** (`readYibei`, `'YIBEI'`): sheet `IV` (PO Number | ITEM | DESCRIPTION "Bra cup M" → size | COLOR | Qauntities(PRS)), đơn vị PAA;
  sheet `PL`: dòng chỉ có PO, rồi CTN | Descripctions | Size | Color | CTNS | Qty/CTN | Quantity — số thùng = CTNS × Qty/CTN (thùng 24 chia
  M 9 + L 170, cột Quantity ghi tổng 179 nên không dùng). Hết `LỆCH PKL` giả (3.573 / 1.160 khớp).
- **Luen Hing** (`readLuenHing` / `readLuenHingPkl`, `'LUENHING'`): hóa đơn PDF mỗi thùng một dòng (`775-775 1 PO: LHT0012200` →
  `WS6206X18(LF610143F) LF610143F 503.00 M USD 0.2010 USD 101.10` → mô tả + màu), gộp theo PO | article | lapdip; `lhArticle`:
  `WR81077-05N` → `WR81077-5` ↔ Supplier Ref `TAPE WR81077/5`; lapdip `LF69932A` ↔ `LF69932-A`. Packing list: thùng + `@ qty` + dòng
  article + dòng tổng thùng. (Lượt 1 không chạy được vì tên file có khoảng trắng không ngắt U+00A0 làm bộ thả file tự động lỗi — trình
  duyệt thật không ảnh hưởng.)
- **Hoa Nghiêm Vina** (`readHoaNghiem` / `readHoaNghiemPkl`, `'HOANGHIEM'`, VND): dòng hàng tách 3 dòng chữ; mã hàng = mảnh cuối dòng
  trên (`YN6044`, `YM661`) + mảnh đầu dòng dưới (`8/3`, `33/7P`); PO giữa hai dấu `/`; màu = đoạn sau dấu `/` cuối (`G08A BROWN`);
  số kiểu Việt `6.110,00`; Invoice Number `1C26THN#00000460`. Phiếu đóng hàng: `1-10 YM66133/7P 1500 M` + mã màu `(N07A` dòng trên +
  `PO:HNV0000600 … BLACK)` dòng dưới → nhóm PO | mã | màu | thùng. Trước đây hóa đơn không đọc ra dòng hàng và phiếu đóng hàng bị dùng
  làm "chứng từ" (3 dòng, 1 `VƯỢT DUNG SAI` 3.790 vs PO 770).

**L3. Bảng kết quả theo bộ** (đáp án = inbound buyer đã điền; "thô" = inbound SAP xuất chưa điền).

| Bộ | Loại | Kết quả v11.13 | Ghi chú |
|---|---|---|---|
| CAPITAL · CARVICO · CHEUNG HING | mẫu riêng | 8/8 · 7/7 · 233/233 | như v11.9–v11.12 |
| CELEB | mẫu riêng, thô | 3 KHỚP (trong dung sai) | Unltd Overdelivery |
| CHUANGJIE | mẫu riêng, thô (IQ đã điền, không số HĐ) | 8/8 SL trùng; 3 `VƯỢT DUNG SAI` thật | buyer vẫn điền 827/254/1098 vượt OTQ |
| DERUN · AIM HIGH | bộ đọc chung, thô | 4 + 2 dòng KHỚP | hàng đã nhập kho trước (L1) |
| DJIC · FUJIAN BAIKAI · BEST PACIFIC · JUNYE · STRETCHLINE ×2 · CHAIN GUAN · DONGGUAN UWORK · HING YIP | bộ đọc chung | 100 % | Junye: 4 dòng `LỖI` là PO không có trong inbound (đúng); Hing Yip: dòng SO260717028 thuộc HĐ khác |
| PADDIES · PRESTIGE · BRUGNOLI | bộ đọc chung + OCR | 100 % | Prestige số HĐ `E 26162`; Brugnoli OCR ~45 s |
| FREETEX | bộ đọc chung | SL 2/2, số HĐ khác cách ghi | buyer `1C26TFT#878`, công cụ `1C26TFT#00000878` (chuẩn ITL); `.doc` thật ra là RTF |
| PT WINNER 115 · 124 | bộ đọc chung | SL 5/5 · 4/4 | 115: file đáp án ghi 04.09.2025, hóa đơn in 04.09.2026; PO hệ cũ → WIN0002700 (L1) |
| FUJIAN HONGGANG · PIONEER · S&M · VINITY · SEAMLESS | bộ đọc chung, thô | hợp lý | Seamless: "PROFORMA INVOICE" thực là debit note phí ép mút → bỏ qua đúng |
| YIBEI · LUEN HING · HOA NGHIÊM | mẫu riêng mới | 2/2 · 4/4 · 5/5 | packing list khớp từng dòng |
| SUNPO | — | không so được | inbound kèm theo là HĐ CI80007160 (10.09), chứng từ CI80007172 (17.09) |
| VANESSA | — | không đọc được | scan mờ, OCR không ra bảng |

## B. Best Pacific — hóa đơn PDF (từ v11.14, 13.10.2026)

Bộ 3 hóa đơn `H26715746-P6`, `H26715749-P6`, `H26715755-P6` (14.10.2026) trên 2 PO `BES0006700`, `BES0010400`. Hóa đơn Excel của chủ
hàng này (`HL26712894-P15`) đã đúng với bộ đọc chung; **hóa đơn PDF thì sai số lượng**: dòng hàng có cả `Delivery Length` / `Usable Length`
(mét) lẫn `N.W.(KG)` / `G.W.(KG)`, bộ đọc chung lấy số kg (217 / 206,6 / 220,1 / 15,23) trong khi `Base Unit of Measure` của inbound là M
(516 / 504 / 523 / 61) — thành tiền vẫn khớp vì so tổng theo dòng hóa đơn nên không bị báo đỏ. Nay có mẫu riêng `readBestPacific`
(`profile: 'BESTPACIFIC'`), nhận theo `BEST PACIFIC` + `Invoice NO`, chỉ cho PDF có lớp chữ.

**B1. Dòng hàng.** Dòng bắt đầu bằng STT + PO (`1 BES0006700 …`) và có ≥ 16 token; đếm **từ cuối**: tiền · đơn giá · cuộn · G.W. · N.W. ·
đơn vị · Deduct Qty · Usable Length · Delivery Length · batch · g/m² · khổ. Phần giữa: `Cust.No` (Material SAP, `/^[A-Z]{3}[A-Z0-9]{9,12}$/`),
`Our Quality#` (`12315M`, `12038-1M`), màu khách hàng (các token giữa Quality và mã màu BP dạng `WP28100HP` / `V+76857HPM`).
Ô dài bị pdf.js đẩy sang dòng trên/dưới: Material thiếu 1 ký tự ở dòng trên + token số đơn ở đầu dòng dưới (`MFKSTCSL000504` + `6`);
màu = phần sau Material ở dòng trên + token đầu còn lại ở dòng dưới (`POTENT PURPLE 19-` + `2520TCX`).
Số lượng = **Usable Length** (計價長度, cột tính tiền; = Delivery Length khi Deduct = 0), `qtyByUnit = { M, KG: N.W. }` để inbound tính KG
vẫn lấy được kg. Gộp các batch cùng PO + Material (`BAINCO WHITE` 182,5 + 76 + 257,5 = 516 m, 3.379,81 USD). `mats = [Material]` → luật
V4 dò thẳng theo Material. Số HĐ: dòng sau `Invoice NO.:`; ngày `2026/10/14` → `14.10.2026`; tổng `Total 總金額(USD)` và `合計` (mét).

**B2. Kiểm thử.** Template inbound dựng lại từ 3 file INB buyer gửi (7 dòng, 2 PO): 746 → 3 dòng 516 / 504 / 523 m `KHỚP (trong dung sai)`,
749 → 61 m `KHỚP`; tổng tiền 10.106,66 / 265,35 khớp. (Hóa đơn 755 chưa có file PDF.)

## M. Gộp nhiều hóa đơn vào một file INB (từ v11.14)

- Ô tick `#mergeInb`. Trong `run()`: khi bật gộp và có ≥ 2 hóa đơn đang chọn có inbound, không xuất file INB riêng mà gom
  `{buf, H, rows, inv}` vào `merged` theo file inbound; sau vòng lặp gọi `buildMergedInb(entries, onlyMatched)` cho từng file, rồi
  (v11.15) **nối** các workbook có cùng tiêu đề dòng 1 vào workbook đầu tiên (`addRow` giá trị của từng dòng giữ lại, cột Invoice date
  định dạng text); khác tiêu đề thì xuất riêng và báo ⚠. Lý do: buyer thường xuất mỗi hóa đơn một file ZMME, nên bản v11.14 (chỉ gộp các
  hóa đơn **cùng** file inbound) không kích hoạt — màn hình vẫn 3 file.
- (v11.15) Đổi bất kỳ ô tick xuất file nào (`mergeInb`, `onlyMatched`, `perReport`, `useQty`) khi đã có kết quả → `run()` chạy lại ngay;
  trước đây công cụ tự chạy lúc thả file nên tick sau đó không có tác dụng cho tới khi bấm lại.
- `buildMergedInb`: nạp template một lần, công thức → giá trị; gom theo số dòng template `row.r` (các hóa đơn đối chiếu trên cùng
  template nên `r` đồng nhất) danh sách `{inv, qty}` của những dòng `matched` / `keepHand`; duyệt **từ dòng cuối lên**: dòng có k hóa đơn →
  `duplicateRow(r, k−1, true)` rồi ghi số/ngày/Invoice Quantity cho r … r+k−1 (chèn dòng chỉ đẩy các dòng phía dưới đã xử lý xong);
  cuối cùng xóa các dòng không mang số hóa đơn nào trong bộ (khi `onlyMatched`), đếm `kept`, `dup`, và `surSum` = Σ `Surcharge Item` của
  các dòng giữ lại (ghi vào nhật ký để buyer đối chiếu phụ phí PO). Tên file `INB_GOP_<HĐ1>+<HĐ2>…_<ngày>.xlsx`.
- (v11.16) Các hóa đơn cùng file inbound chia sẻ phần còn nhận qua `preConsumed` (mục IG) — dung sai được cộng dồn đúng khi hai hóa đơn
  cùng giao một dòng PO.
- Công cụ không bao giờ ghi `Surcharge Item` / `Surcharge Header`: giá trị này do SAP xuất theo dòng PO; công cụ chỉ đọc để so với
  phụ phí trên hóa đơn (H4) và in trong sheet hóa đơn.

## IG. Inkava đi gia công in — HĐ GTGT không có PO SAP (từ v11.16, 13.10.2026)

- **Nhận diện** (`isInkavaGiaCongText`): có `INKAVA` và dòng dạng `PO\d{4,}- [A-Z]{2,4}-[A-Z0-9]+- F\d{5,}`; không trùng với mẫu Inkava
  mua phụ liệu (`PODUY0095800- Label…`, PO SAP có chữ). Trước v11.16: parseInvoice không bắt được PO (`PO16431` không có chữ) → 7 dòng
  `THIẾU FILE PO`, hóa đơn thứ hai không được ghép inbound (luồng trimming ghép inbound 1:1).
- **Đọc** (`readInkavaGiaCong`, `profile: 'INKAVAGC'`, VND, đi luồng vải): số HĐ `1C26TKV#00000599`, ngày; mỗi dòng → mã in = 4 chữ số
  cuối mảnh giữa (`LCB-3C8072` → `8072`, `LCB-S58059` → `8059`), `po = ''`, `inv.hasSapPo = false`, đơn giá / thành tiền kiểu Việt; tổng
  `Cộng tiền hàng`, `Tổng số lượng`.
- **Dò inbound**: không có PO → dò trên toàn bộ PO của inbound (PO số thuần `4500018565` qua `poSap` giữ nguyên); `artHit('8072', …)`
  trúng *Supplier Ref* `Print S27: 8072 body`; điểm = đơn giá trùng (+1); mọi dòng cùng Material `SPRIPSZZ0038` → `sameMat` → chia FIFO
  theo PO tăng dần (`KHỚP (chia nhiều PO)`). Ghép file inbound: `supHit` nay kiểm Partner Name **chứa** 6 ký tự đầu tên chủ hàng
  (`CONG TY CO PHAN INKAVA` ⊃ `INKAVA`; trước đây đòi bắt đầu bằng nên không ghép).
- **Nhiều hóa đơn cùng inbound — `preConsumed` (luật chung mới):** `run()` xếp các hóa đơn cùng file inbound theo ngày rồi số HĐ; sau
  mỗi hóa đơn, `alloc[].r` (số dòng template) được cộng vào `consumedByInb[file]` và truyền cho hóa đơn sau qua `opts.preConsumed`;
  trong `analyzeFab`, `roomRaw` / `roomOf` / `isOpen` (FIFO) / `room` trừ phần này, ghi chú "Hóa đơn trước (cùng inbound) đã lấy …".
  Báo cáo chi tiết từng hóa đơn (chạy lại `doAnalyze`) dùng cùng snapshot nên không cộng đôi.
- **Kết quả bộ thử** (`inv 599 + 626`, inbound 7 dòng / 5 PO): 599 → `8072` 19.037 = …565 10.386 + …566 8.651; `8059` 3.168 (còn 3.188).
  626 → `7859` 8.489 / 9.030; `8072` 8.547 vào …566 (còn 9.308 sau 599); `8066` 3.542 / 8.911; **`8059` 3.218 > còn 3.188 → `VƯỢT DUNG SAI`
  thừa 30** (OTQ = PO); **`8065` 13.102 > 5.464 + 120 → `VƯỢT DUNG SAI` thừa 7.518** (phần thừa ghi vào dòng …997 kèm cảnh báo đỏ — có thể
  còn PO khác chưa xuất trong inbound). Gộp → một file `INB_GOP` 9 dòng (…565-8059 và …566-8072 nhân đôi, mỗi dòng một số HĐ).

## U. Fujian Unitex — hóa đơn Excel có surcharge theo dòng (từ v11.17, 14.10.2026)

- **Nhận diện** (`fabProfile` → `'UNITEX'`): 30 dòng đầu có `UNITEX` + tiêu đề cột `QUALITY P/N` + `CUSTOMER PO`. Trước v11.17 đi bộ đọc
  chung: không đọc được số HĐ (`INB_CHUA-CO-SO-HD_…`), báo "không ghi đơn vị — coi như M" dù hóa đơn ghi `330 M`.
- **Đọc** (`readUnitex`): số HĐ = ô đầu tiên sau nhãn `No.` **khác nhãn** (ô gộp B10:D10 lặp "No." sang C, D), bỏ dấu `:`/`：` đầu; ngày
  tương tự sau `Date.` → `parseDateCell('2026-10-08')`. Mỗi dòng: `po` = *CUSTOMER PO.*, `article` = *QUALITY P/N*, `colorText` = *COLOUR*
  (`Syrah` khớp `SYRAH RED` qua `colorScore`), số lượng + đơn vị tách từ `330 M` (`unitKey`), đơn giá / thành tiền lấy số trong `USD 2.958`,
  tiền tệ lấy từ chữ đầu cột đơn giá, `surcharge` = số trong `USD50`. Dừng ở dòng `TOTAL` (tổng SL `1424 M`, tổng tiền) hoặc `SAY TOTAL`.
- **Giá trị**: `amountInclSur: true` — thành tiền dòng = SL × đơn giá + surcharge; so với inbound: SL × *Gross Price* + *Surcharge Item*
  (50 trên ba dòng `1SR0206SN`). Không có packing list (`pkl: null`).
- **Kết quả bộ thử** (`77FZ10L024SAV` / inbound thô `UNI0000700`, 6 dòng, Delivered 5 / 3): 6/6 dòng ghép đúng PO + article + màu, Invoice
  Quantity 397 / 330 / 348 / 126 / 113 / 110 (hai dòng `2S0761CN` vượt PO trong dung sai OTQ). Ba dòng `1SR0206SN`: **đơn giá hóa đơn 2,62 ≠
  PO 2,70** → `LỆCH GIÁ TRỊ` thật (tổng HĐ 4.244,23 so với tính theo PO 4.272,15, lệch 27,92); surcharge 50/dòng khớp *Surcharge Item*.

## IP. Inkava — HĐ GTGT ghi thẳng PO SAP số thuần (từ v11.18, 20.10.2026)

- **Nhận diện** (`isInkavaPoText`): có `INKAVA` + `PO45\d{8}-` và **không** phải dạng gia công (`isInkavaGiaCongText` xét trước). Trước
  v11.18 đi luồng Inkava phụ liệu (trimming): PO số thuần không bắt được → mọi dòng `THIẾU FILE PO`.
- **Đọc** (`readInkavaPo`, `profile: 'INKAVAPO'`, VND, luồng vải, `hasSapPo` mặc định): số HĐ `1C26TKV#00000632`, ngày. Bảng gom theo
  **khối**: dòng `PO45…- <head>` (không STT) mở khối; dòng số `STT [chữ] PCS SL ĐG TT` gắn vào khối đang mở (hoặc mở khối mới nếu PO nằm
  cùng dòng); dòng chữ còn lại là phần nối (`SPRIPSZZ0045( T14102U-W_QHH PREMIUM)`, `04101U)`). Bỏ qua `STT…` lặp đầu trang,
  `tiep theo trang truoc`, `1/4`. Mỗi khối: `po`, `material` = `[A-Z]{8}\d{4}`, phần ngoặc, `refText` = head bỏ mã vật tư / ngoặc / `-`
  `,` cuối, chuẩn `A- B` → `A-B`; `refTokens` = token chữ-số của refText.
- **Dò inbound** (`refPick`, sau bước PO + Material): (1) `AZ(Supplier Ref) === AZ(refText)` → (2) mọi token HĐ ⊆ token(Supplier Ref +
  mô tả) → (3) mọi token Supplier Ref ⊆ token HĐ (HĐ ghi dài hơn: `REF_01 Printing L15xW15MM,` ⊇ `REF_01`; `KNIT-FW26-312360 Embroidery`
  ⊇ `KNIT-FW26-312360`). Điểm +2 khi đã lọc đúng mã (không cần màu / giá để vượt ngưỡng). Không có packing list.
- **Nhiều dòng HĐ → một dòng inbound** (HĐ 632: 3 dòng cùng PO + material khác mã ngoặc; HĐ 649: 5 dòng `REF_01-…`) cộng dồn qua
  `consumed` (191 / 7.799 ≤ PO 222 / 7.918). Nhiều HĐ cùng PO (4500018262 trên 647 + 675 + 676; 4500018343 trên 639 + 667) chia sẻ
  phần còn nhận qua `preConsumed` (mục IG).
- **Kết quả bộ thử** (10 HĐ, 156 dòng, 54 PO, một ZMME 221 dòng): 156/156 ghép đúng; gộp → `INB_GOP` 148 dòng, Σ Invoice Quantity
  từng HĐ = Tổng số lượng HĐ. Cảnh báo thật: 10 `VƯỢT DUNG SAI` (638: 4500018344 +185; 639: 4500011572 `WTI-FW26-350063` +35,
  4500018343 +0,02 / +1 / +16,96; 667: +9 / +3 / +9 / +10,16 / +30,04) và 1 `LỆCH GIÁ TRỊ` (639: 4500013475 `KNIT-FW26-340988` 2.200
  ≠ 2.860).

## K. Kiyohara Việt Nam — HĐ GTGT song ngữ, PO hệ cũ (từ v11.19, 21.10.2026)

- **Nhận diện** (`isKiyoharaText`): `KIYOHARA` + `HÓA ĐƠN GIÁ TRỊ GIA TĂNG` / `VAT INVOICE`. Trước v11.19: bộ đọc chung → 5 dòng
  `THIẾU FILE PO`, inbound không ghép (PO `KIYOHARAVN-0003` không có trong inbound).
- **Đọc** (`readKiyohara`, `profile: 'KIYOHARA'`, VND, `hasSapPo: true`): số HĐ `Số (No.) : 476` + `Ký hiệu (Serial) : 1C26TVN` →
  `1C26TVN#00000476`; ngày `Ngày (Date) 20 tháng (month) 10 năm (year) 2026`. Thân bảng từ `(1) (2) (3)…` đến `Tỷ giá / Cộng tiền hàng`,
  bỏ dòng trang (`trang 1/2`, mã cơ quan thuế, đầu trang lặp). Dòng số `STT Cái SL ĐG TT`; tên hàng = dòng ngay trên; phần đuôi = các dòng
  tới trước tên hàng của dòng kế. `poRaw` = `(PO: …)`, `poOld = true` khi không phải mã SAP; `article` = từ đầu trong ngoặc mô tả
  (`SS-21`); `Cái` → PCS.
- **PO hệ cũ → SAP** (`poBySerial`, trong nhánh `it.poOld` của analyzeFab, sau khi tra file PO nếu có): `<TÊN>-<n>` → PO SAP có phần số
  = n × 100 và 3 chữ cái là dãy con của TÊN (`KYH` ⊂ `KIYOHARAVN`); chỉ nhận khi đúng MỘT PO của inbound thỏa (PT.WINNER1-0667 ↔
  WIN0002500 không thỏa → vẫn đi onePoByArtColor như cũ). Ghi chú nêu rõ là suy luận và gợi ý tải file PO SCAF-SCAX.
- **Dòng không ghi PO** (`onePoByArtColor`, luật chung sửa): chỗ còn nhận tính **gộp các dòng cùng PO** (trước: từng dòng phải đủ);
  inbound không ghi màu → không xét màu. Ưu tiên PO chưa có trên hóa đơn → `KYH0000300` (16.800 ≤ 17.307 gộp 6 dòng).
- **Chia nhiều dòng cùng PO** (luật chung mới, chỉ khi mọi dòng trúng cùng một PO): hai lượt FIFO theo thứ tự dòng — lượt 1 lấp
  `Quantity − Delivered`, lượt 2 mới dùng phần dung sai tới OTQ; số nguyên khi SL chứng từ và PO đều nguyên (phần dư cộng vào dòng cuối).
  Nhãn `KHỚP (chia nhiều dòng)` (trước đây ghi nhầm "chia nhiều PO"). Các trường hợp nhiều PO giữ nguyên thuật toán cũ.
- **Kết quả bộ thử** (`476` + inbound 19 dòng / 4 PO): 5/5 dòng đúng PO, 15 dòng inbound điền số nguyên, Σ theo dòng HĐ = 16.800 / 9.000 /
  2.200 / 4.100 / 4.200; tổng tiền 47.685.100 khớp. Hồi quy 32 bộ + Inkava + Unitex không đổi.

## VN. Vanessa — hóa đơn scan có kẻ ô, OCR từng ô (từ v11.22, 23.10.2026)

- **Nhận diện** (`isVanessaText`, chỉ trên nhánh `ocr`): `VANESSA INTERNATIONAL` + `INVOICE`. Trước: OCR cả trang → bộ đọc chung không ra
  dòng hàng → `scan`.
- **`ocrTableRows(file, {colorWord})`** (`src/app-all.js`, cạnh `ocrPdfPages`): trang 1 scale 4; lượt 1 OCR cả trang lấy từng chữ + bbox;
  mốc dòng = chữ Amount (`/^U[S5s$§].{0,2}\d|^\d+\.\d{2}$/`, nửa phải trang); dải dòng = bbox ± 55 % chiều cao; mép trái = x1 chữ màu
  (`WHITE`, `BISCUIT`), mép phải = x0 Amount, lấy **trung vị** cả bảng cho dòng OCR thiếu chữ; đường kẻ dọc = cột điểm tối ≥ 55 % chiều cao
  dải; các đoạn giữa đường kẻ → OCR từng ô bằng **worker riêng** (`ocrCellWorker`, không làm bẩn tham số worker chính): phóng 3–4×, PSM 7 →
  7 nhị phân → 8 → 13 → 10 → 8; ô có nét chữ hẹp (< 16 px × scale) thử PSM 10 trước. Ô ra `^\d*\.\d{1,4}$` (< 100) = Price, ô trái = Qty,
  trước nữa = Size; thiếu Price → lấy số thập phân cuối trong chữ OCR cả trang của dải dòng. Amount: OCR ô với whitelist `0-9.US$`.
- **`readVanessa(lines, rows)`**: số HĐ `NO. H9424`, ngày `OCT 21,2026` / `SEP42026`; PO `VIH\d{7}` hoặc `VANESSA-\d{3,5}` (mã cũ →
  `poOld`, inbound một PO thì dùng PO đó); mã `B\d{6}-\d` (sửa `[B8]?\d{6}-?\d`); màu = chữ sau mã; `SURCHARGE` → `surchargeHeader`,
  `amountInclSur: false`. Ràng buộc thành tiền = SL × đơn giá: thiếu đơn giá → thành tiền / SL; thiếu SL → thành tiền / đơn giá; lệch →
  thử đơn giá `0.` + chữ số (`04` → 0,4) rồi SL = round(thành tiền / đơn giá). `size` + `sizeOcr: true`; `LL` → `L`.
- **`fixOcrSizes(inv, rows)`** (đầu `analyzeFab`, chỉ khi có `sizeOcr`): gom dòng theo PO + mã; size hợp lệ = size của các dòng inbound cùng
  mã; dòng có size không hợp lệ → chọn trong các size chưa dòng nào nhận: trùng đơn giá → trùng số PO → còn đúng một size; ghi chú "Size OCR
  … — chọn size …". H9258: `0` → 3 (đơn giá 0,287), `84` → 8 (size còn lại).
- **Kết quả**: H9424 15/15 (không có inbound); H9258 9/9 trùng file điền tay (Surcharge Item 25 + 77 = header 102 → `surMatch`).

## MT. Mainetti — HĐ GTGT VNPT, một PDF nhiều hóa đơn, phiếu xuất kho (từ v11.23, 23.10.2026)

- **Tách file nhiều hóa đơn** (`classify`, nhánh PDF chữ): khi `isMainettiText`, lấy dòng theo từng trang (`linesFromPages([p])`), số HĐ
  mỗi trang từ `Số (No) : 00021264`; trang không có số (trang trắng / chữ ký) gộp vào hóa đơn trước; ≥ 2 hóa đơn → `kind: 'multi'` với
  `parts[] = { file: new File([file], 'tên [HĐ 21264].pdf'), out: {kind:'fab', fab, lines} }`. `acceptFilesNow` nhận `multi`: ghi CACHE /
  PDF_PAGES cho từng file con, thêm từng mục vào `STATE.items` (khóa tên + thư mục + cỡ), báo "gồm N hóa đơn — đã tách".
- **`readMainetti(lines)`**: serial `Ký hiệu (Series) : 1C26TML`, số, ngày; PO `MN\d{8}(?![0-9])` (dính `_`), style `R\d{5}[A-Z]\d{5}`,
  OD `6000\d{6}` (`pklNos`). Bảng bật từ dòng `Code`, tắt ở `Tỷ giá` / `Tổng (Sub`. Dòng số `STT 8số [mô tả] Đvt SL ĐG TT`; dòng chữ: nếu mô
  tả dòng trước kết thúc bằng `-` (hoặc trống) và dòng này không mở mô tả mới (`Nhãn|Móc treo|Tem|…`) → nối vào dòng trước; ngược lại là
  phần đầu mô tả dòng kế (`buf`). `article` = mã 8 số, `pklKey = 'MAINETTI|' + mã`, `po = ''`, `poOld` (PO Mainetti không phải SAP), VND,
  `hasSapPo: false`. Kiểm: Σ thành tiền / Σ SL của 19 hóa đơn = `Tổng (Sub Total)`.
- **`readMainettiPxk`** (`isMainettiPxkText`: MAINETTI + DELIVERY NOTE + OD, không có VAT INVOICE): dòng `1 WIB-10 51005002 - Cái 660 2,640
  2,640 4 38X38` → nhóm theo mã 8 số, `total` = SL thực giao, `pklNo` = OD; genpkl cùng profile. `buildGroups`: `byPkl` nay xét cả danh
  sách `pklNos` của dòng hóa đơn (một hóa đơn gom nhiều OD).
- **Ghép inbound (v11.24)**: PO SAP = `MN\d{8}` trực tiếp (`poSap` giữ nguyên vì ≥ 7 chữ số); `headerIndex`/`readInbRows` đọc thêm
  `sku` (Customer SKU Code), `dsm` (DSM Code), `custArt` (Customer Articel Code). `parseLabel(desc)`: tách theo `-` → model (6 số), SKU
  (7 số), `S\d`, `V\d`, size = các mảnh giữa SKU/model và `S\d` (bỏ chữ biến thể A/B/C đứng ngay sau model; bỏ `,L33`, `2XLL34` → `2XL`);
  `article` = model, `refTokens = [model, S?, V?]`, `size`, `sku`. `refPick` xét token trong Supplier Ref + mô tả + Specification + SKU +
  DSM + Customer Articel Code. Điểm: `it.sku && r.sku` → ±3. Text VNPT ở dạng NFD → `normalize('NFC')` trước khi so chữ `Nhãn`.
- **Kết quả**: 424/441 KHỚP (416 + 4 chia nhiều dòng + 4 giao thiếu), 16 LỖI (PO không có trong inbound), 1 VƯỢT DUNG SAI thật; Σ IQ / Σ tiền
  từng INB = hóa đơn. Ghi chú "PO còn N dòng màu khác" chỉ liệt kê màu khi inbound có màu.

## AD. Avery Dennison — HĐ GTGT Viettel + DELIVERY NOTE (từ v11.25, 27.10.2026)

- **`readAveryVat`** (`isAveryVatText`: AVERY DENNISON + HĐ GTGT + `Delivery #`/`Sales Order`): dòng số `STT SO(8–10 số) DN(9–11 số) … SL ĐG TT VND`
  (dấu phẩy thập phân); PO khách = `([A-Z]{3}\d{7})/(\d*)` ở dòng trên + `^(\d+)/(\d{5,7})` ở dòng dưới → `order` = mảnh ghép (`5`+`22881`),
  `poNum`; mã hàng = chuỗi giữa `..` và `.` trong mô tả (`LANDS' END..PT25-LE.7CP…`); trang 2 lặp dòng → bỏ trùng theo STT + SL + TT.
  Item: `po`, `article`, `refTokens = [order, poNum]`, `pklNo` = DN, `pklKey = 'AVERY|PO|order|poNum'`, `sizeSplit: true`.
- **`readAveryDn`** (`isAveryDnText`): dòng đầu `SL SL EA 1-323012-000-02 PT25-LE 149684907 1.1 AVV0117400/` + ghép mảnh PO khách ở 1–3
  dòng kế (`522881/23455` + `6`); các dòng `;COLOR:SIZE:QTY` → nhóm `key = itemKey|size`, `size`, `color`, `total`; genpkl cùng profile,
  ghép theo `pklNo` = DN.
- **`expandBySizes(inv, pkl)`** (đầu `analyzeFab`, luật chung): item có `sizeSplit` + `pklKey`; các nhóm `g.itemKey === it.pklKey` có `size`
  và Σ total = SL dòng → thay dòng bằng từng dòng size (qty, amount = qty × giá, `pklKey = g.key`). Không khớp tổng → giữ nguyên dòng gộp
  (rơi về splitSize nếu tổng PO bằng).
- **Dò inbound**: `refPick` rule 2 — token {522881, 234556} ⊆ token(Specification `522881-PT25-LE-TYP -2-PO 234556`) → loại các dòng PO
  234168 / 234570; lọc size → đúng 1 dòng. Kết quả 27/27, Σ IQ = 940.

## PP. Phú Cường Plus — mould cup / hydropad theo cặp, SKU 7 số (từ v11.35, 08.11.2026)

- **`readPhuCuongPlus`** (`isPhuCuongPlusText`: PHÚ CƯỜNG PLUS + HĐ GTGT; `isPhuCuongText`/`isPhuCuongPklText` loại trừ PLUS): dòng số
  `^(STT) (mô tả giữa) (cặp|Cái|…) SL ĐG TT$` (SL `1.324` kiểu Việt); mô tả = dòng chữ phía trên + phần giữa + **dòng đuôi** (có `\d{7} [A-Z]\d{2}[A-Z]`,
  hoặc dòng kế không mở mô tả mới `size \d{2}`). PO từ `Theo đơn đặt hàng số PC20002100` (một PO/hóa đơn). Số HĐ `Ký hiệu : 1C26TYY` + `Số : 00000113`
  (cùng dòng với ngày). Item: `article = model AF7198` (`AF[- ]?\d{4}`), `altArticles = [mã khách 98xxxxxxxx]`, `sku` (7 số không dính số khác), `custArt`,
  `size` (`size 46`), `colorText = "N00A WHITE"`, `colorCode`, `unit = PAA` (cặp), `pklNo` = số HĐ, `pklKey = 'PCPLUS|PO|sku'`.
- **Dò inbound**: pool theo artHit(AF7198 ∈ Material Description / Supplier Ref `AF7198` · `9810058225 -AF 7198 NEW EVA` · `… CUP AF2125_ …`) ∪ altArticles;
  lọc size (`docSize && pool.some(r => r.size)`); chấm màu ×3 + SKU (`it.sku === r.sku` +3 / −3) + giá. Mỗi SKU một dòng → 30/30 đúng.
- **`readPhuCuongPlusPkl`** (`isPhuCuongPlusPklText`): sheet có tiêu đề `Carton No … Color code … Size … Qty`; `INV : 00000113` → `pklNo`; dòng
  `PO# PC20002100` đặt PO cho các thùng dưới; `Color code` = `SKU màu`; `itemKey = 'PCPLUS|PO|sku'`, `key = itemKey|thùng`, dừng ở `TỔNG`.
  genpkl cùng profile ghép theo `pklNo` = số HĐ (byPkl +8).
- Set26: 30/30 KHỚP / KHỚP (giao thiếu), 3 LỆCH GIÁ TRỊ thật (HĐ 113 size 44/46/48: 13.817 ≠ PO 16.424).

## PC. Chỉ May Phú Cường — HĐ GTGT MISA, PO đứng riêng một dòng + packing list Excel theo thùng (từ v11.34, 07.11.2026)

- **`readPhuCuong`** (`isPhuCuongText`: PHÚ CƯỜNG + CHỈ MAY + HĐ GTGT, chữ bỏ dấu): bảng hàng từ `STT Tên hàng hóa` tới `Cộng tiền hàng`.
  Dòng số `^(STT) (Cuộn|Cái|…) SL ĐG TT$` (số kiểu Việt `362,00` / `31.000,00`); mô tả = các dòng chữ phía trên + **dòng chữ ngay dưới** khi mô tả
  chưa kết thúc bằng mã màu `^[A-Z]\d{2}[A-Z]$` (`G17C`). Dòng PO `^(STT) (R\d{5}[A-Z]\d{5})-([A-Z]{2}\d{8})-([A-Z]{2}\d{2})$` → `poSap`
  (`PC10006400`) gán cho mọi dòng hàng phía trên chưa có PO (một hóa đơn có thể nhiều PO, mỗi PO một dòng STT sau nhóm hàng của nó).
- **`pcThread(desc)`**: brand UNISPUN/UNITEX/UNICORE, Recycled, Tex, `n/m` / `nD`, `NNNNm` → `code` = `SSP402` / `TXP150D` / `PPC40` + `-RE` +
  `-5000`; `sap` = `UNISPUN-RECYCLED-40/2(TEX27)` (theo sheet ẩn của PKL, có thể là tên vật tư SAP). Item: `article = code`, `altArticles`
  = [`sap`, `UNITEX 200D`, `UNITEX-200D`, `TXP200D`], **`refTokens = [brand, …TOK(count)]`** (`UNITEX 200D` · `UNISPUN 40 2` · `UNICORE TEX 40`;
  SAP Supplier Ref `UNITEX RECYCED 200D/1 (TEX24)` / `THREAD UNISPUN REC 40/2` / `UNICORE RECYCLED TEX 40 (TICKET 80)` → `refPick` rule 2),
  `colorText = colorCode = mã màu` (Color SAP `G17C BLUE`), `unit = ROL` (Cuộn ↔ Base Unit ROL), `pklKey = 'PHUCUONG|PO|AZ(code)|AZ(màu)'`,
  `hasSapPo`, `amountInclSur`. Số HĐ `serial#8 số`, ngày từ `Ngày (Date) 04 tháng (month) 11 năm (year) 2026`.
- **`readPhuCuongPkl`** (`isPhuCuongPklText`: PHÚ CƯỜNG + PACKING LIST/DELIVERY NOTE trong 12 dòng đầu): tiêu đề `PO NO … DESCRIPTION … COLOR …
  QUANTITY`; PO SAP tách từ `R…-PC10006400-SS27`; `itemKey = 'PHUCUONG|PO|AZ(code)|AZ(màu)'`, `key = itemKey|thùng`, dừng ở `TOTAL` / `TỔNG`.
  Trả `pkl.splitByPo = true`.
- **`buildGroups` (app-all.js)**: genpkl có `splitByPo` + profile → gắn vào **mọi** chứng từ cùng profile có PO trùng, chỉ các nhóm thuộc PO
  của chứng từ đó (sao chép nhóm), không qua bước chọn "best" một hóa đơn.
- Kết quả set25: 8/8 HĐ, 29/29 dòng khớp PKL (38 kiện cho 7 HĐ, Σ 2.674; 30 kiện riêng cho HĐ 5267, Σ 2.521); inbound ZMME 29 dòng →
  29/29 KHỚP, 8 file INB đúng PO, Σ IQ = Σ Quantity.

## OF. Điền order form supplier từ PO SCAVI — `order.html` (từ v11.40, 11.11.2026)

- **Kiến trúc**: `src/order.js` (IIFE, `OrderCore` xuất cho Node để kiểm thử) + `src/order-src.html`; `build.py` ghép thành `site/order.html` → `order.html`.
  Không dùng ExcelJS: xlsx đọc/ghi ở mức zip + XML để giữ nguyên mọi phần không sửa.
- **Zip**: `zipRead` (EOCD → central directory → entry {name, method, crc, csize, usize, time, date, extAttr, comp}); `zipEntryText` giải nén
  `deflate-raw` bằng `DecompressionStream`; `zipWrite(zip, changed)` chép nguyên dữ liệu nén của entry không đổi, entry đổi nén lại bằng `CompressionStream`
  (CRC32 tự tính), ghi lại local header + central directory + EOCD.
- **Đọc sheet nhẹ**: `parseSharedStrings`, `parseSheetCells` (regex `<c …>`, thuộc tính `r` có thể không đứng đầu — PO SCAVI ghi `<c t="s" r="A18" s="22">`),
  giá trị theo `t` (s / inlineStr / str / b / e / số); `openBook` đọc `workbook.xml` + `_rels` để ánh xạ tên sheet → đường dẫn.
- **Ghi ô** `setCell(xml, ref, {num}|{text}, styleHint)`: tìm `<row r>` rồi `<c r>` trong sheetData (hỗ trợ self-closing), thay cả phần tử, giữ `s`;
  chữ ghi `t="inlineStr"`; ô công thức không ghi đè; thiếu ô/dòng → chèn đúng thứ tự cột/dòng với style gợi ý (ô cùng cột phía trên). `forceRecalc`
  thêm `fullCalcOnLoad="1"` vào `<calcPr>`.
- **PO SCAVI** `readScaviPo`: dòng tiêu đề có `MATERIALCODE` + `QTY…`; cột theo nhãn; dòng hàng = `No.` số nguyên + Material; ngày serial → dd/mm/yyyy;
  phần đầu theo nhãn → ô có giá trị kế bên phải (`PO No:`, `Order Date:`, `Supplier:`, `Buyer/Invoice To:`, `Address:` lần 2, `Tax Code:` lần 2); `etdMin`.
  `parseSpec(spec, itemCode)`: style 6 số đầu; bỏ item code; phần còn lại `[COO-]màu-size`.
- **Hồ sơ** `AVERY_ID_LABEL`: detect sheet có `UPC_BARCODE_IN` + cột "Quantity" cùng dòng; ưu tiên sheet `REGULAR`; plan: PO `AZ(supRef) === 'ID'`,
  khóa `style|AZ(màu)|AZ(size)`; `zeroMissing` ghi 0; header theo nhãn `PO#`, `Order Date:`, `Request Ship Date:`, `BILL TO :`, `ADDRESS :` → ô kế phải, chỉ khi trống.
- **Hồ sơ** `AVERY_SIZE_FORM`: detect `Customer Item#` + `US Size` + `Quantity` cùng dòng; sizes = ô cột US Size liên tiếp dưới tiêu đề; `options()` → style
  ứng viên trong PO (theo item code trong Supp. Ref / Spec), chọn sẵn theo ô *LE style#* (6 số) hoặc tên file, màu/COO theo token tên file; plan lọc style/màu/COO,
  cộng theo size; header `PO#`, `Order Date:`, `Request Ship Date:`, `Bill to Company Name:`, `Bill to Address:`, `LE style#`.
- Kiểm thử Node (`order_test.mjs`): xóa số lượng rồi điền lại → trùng 307/307 và 9/9 với bản buyer điền; zip chỉ đổi `xl/workbook.xml` + sheet điền.

## Thay đổi của v11.62 (31.12.2026) — chia PO hai lượt (Quantity trước, dung sai sau); biên an toàn rộng hơn cho nhóm nhiều item nhỏ

Lô J&H Yubo **1C26TYY#00002366**: SAP chặn J&H0009000 item 4360 MFKNRBSL0141002 AL5 NIDUS. Tool điền 10,079 kg = đúng trần
32,979 (ZMME 32,986, lý thuyết 32,9847, biên 0,005) trong khi J&H0009100 cùng mã còn trống 7,559 kg DƯỚI Quantity. Hai sửa đổi:

1. **Chia PO hai lượt.** Khi chứng từ ghi nhiều PO, lượt 1 chỉ lấp từng PO đến `Quantity` (trừ Delivered, lô trước, hóa đơn trước
   trong cùng lượt), lượt 2 mới dùng phần dung sai, vẫn theo thứ tự PO đúng giá → PO cũ → mới → PO ngoài chứng từ. Lô 2366 AL5 NIDUS
   35 kg: J&H0008500 21,039 + J&H0009000 8,514 + J&H0009100 5,447 — không dùng dung sai. Lô 2350 UFT BLEU FRANCE: 424,422 (J&H0009400,
   hết Quantity) + 728,378 (J&H0009700) thay vì 522,11 + 630,69. Chỉ dùng dung sai khi mọi PO đã đầy Quantity (GH0 ARGENT lô 2350).
2. **Biên an toàn theo số item.** Số item trong nhóm không biết, nhưng ZMME làm tròn thường từng item nên `Over Tolerance Qty` vượt
   `Quantity × (1 + %)` càng nhiều khi càng nhiều item → biên = max(0,01; 0,0001 × Quantity; 20 × phần vượt đó), tối đa 0,5.
   J&H0009000 AL5 NIDUS: vượt 0,0013 → biên 0,026 → trần 32,958. Đơn vị số nguyên (PCS) không trừ biên.

---

## Thay đổi của v11.61 (30.12.2026) — trần SAP = tổng trần TỪNG item làm tròn xuống (đọc từ mã nguồn ZMME0032 + EKES); biên an toàn; cột Item Tolerance Ceiling

Tra SAP PRD 30.12.2026 (EKES, EKPO, LIPS, LIKP, EKBE và mã nguồn ZMME0032) cho lô J&H Yubo **1C26TYY#00002350**:

- Hai dòng GH0 ARGENT bị chặn **không có** delivery nào đang mở (4.270 dòng EKES, không dòng nào MENGE ≠ DABMG) → giả thuyết
  "lô trước chưa nhập kho" ở v11.60 **sai** cho lô này (tính năng thả kèm INB cũ vẫn giữ cho trường hợp thật sự có delivery mở).
- Một dòng ZMME là một **nhóm** nhiều item PO cùng mã vải + plant + giá + lapdip + specification + supplier ref + model + SKU
  (J&H0009400 MFKNSJML0060007 = 100 item 3 %; J&H0009700 = 17 item 5 %). SAP kiểm "Total qty. is over tolerant qty." theo
  **trần từng item** = MENGE × (1 + %) làm tròn XUỐNG 3 số lẻ, cộng lại: 6.395,027 và 1.183,884; còn `Over Tolerance Qty` trên
  ZMME là tổng trần các item làm tròn thường: 6.395,093 và 1.183,895. Chênh 0,066 và 0,011 kg đủ để SAP báo lỗi khi điền sát trần
  (file v2 của Thu Hằng: 235,267 − 235,208 = 0,059 và 1.183,892 − 1.183,884 = 0,008 vượt). Phần thừa SAP dồn vào item đầu tiên
  còn dưới trần và chỉ item đó báo đỏ. Từ 26.11.2026 vượt bao nhiêu cũng lỗi.

Tool không thấy từng item nên từ v11.61:
1. Có cột **`Item Tolerance Ceiling`** (hoặc `Tolerance Ceiling`, `Max Receivable`) trên file inbound = tổng trần từng item do
   ZMME0032 xuất thêm → dùng thẳng, không cần biên. **Đề nghị bổ sung cột này vào ZMME0032** (Σ floor3(MENGE × (1 + UEBTO/100)) theo nhóm).
2. Không có cột → trần = min(ZMME, Quantity × (1 + %) làm tròn xuống) **trừ biên an toàn 0,0001 × Quantity** (tối thiểu 0,005,
   tối đa 0,5; đơn vị số nguyên không trừ). Mỗi item mất < 0,001 nên biên đủ khi item trung bình ≥ 10 kg. Lô 2350: J&H0009400 GH0
   nhận tối đa 234,767 (SAP thật 235,208), J&H0009700 1.183,779 (SAP 1.183,884), phần dư 38,954 sang J&H0022900 (trần 39,475).
3. Ghi chú nêu rõ "ZMME ghi 6395.093 → 6394.586 = 3 % của 6208.822 làm tròn xuống, trừ biên 0.5".

---

## Thay đổi của v11.60 (30.12.2026) — lô trước chưa nhập kho (thả kèm file INB cũ), PO bổ sung ngoài chứng từ, PO đã giao vượt số đặt

> **Đính chính (v11.61):** tra EKES cho thấy lô 2350 KHÔNG có delivery đang mở; nguyên nhân thật là trần từng item làm tròn xuống (xem v11.61).
> Tính năng thả kèm INB cũ chỉ dùng khi SAP thật sự còn delivery chưa nhập kho (EKES MENGE ≠ DABMG).

Lô J&H Yubo **1C26TYY#00002350** (PKL `PKL_SCAVI__Dec_26_Bulk_HD_2350.xlsx`, 8 mã, 6.182,9 kg, 267 cuộn): SAP vẫn chặn 3 dòng dù đã điền
đúng trần (v11.59). ZMME 30.12 cho thấy `Delivered Qty` của UFT BLEU FRANCE J&H0009400 vẫn 2.842,749 như ngày 22.12, trong khi lô
1C26TYY#00002301 đã tạo delivery 420,1 kg trên dòng đó → SAP tính cả delivery đã tạo nhưng kho chưa nhập, ZMME thì không. Ba sửa đổi:

1. **File INB lô trước = delivery đã tạo, chưa nhập kho.** File `INB_…xlsx` đã xuất (mọi dòng đều có `Invoice Number`) thả kèm ZMME
   được nhận là loại mới `inbopen`; số `Invoice Quantity` của nó trừ khỏi chỗ còn nhận của dòng PO + Material tương ứng (`r.open`), ghi
   chú "Lô trước đã tạo delivery, chưa nhập kho: J&H0009400 420.1 (INB_….xlsx) — đã trừ khỏi chỗ còn nhận". Lô đã nhập kho rồi thì
   KHÔNG thả (ZMME đã cộng vào Delivered, thả nữa là trừ hai lần). Không có ZMME mà chỉ có file INB cũ → vẫn dùng làm inbound như trước.
2. **Chia sang PO ngoài chứng từ.** Ô PO ghi nhiều PO mà các PO đó (kể cả cùng Material ở PO khác trên chứng từ) không đủ chỗ → mở
   thêm dòng **cùng số Material** ở PO có trong inbound nhưng KHÔNG ghi trên chứng từ (PO bổ sung buyer vừa tạo: J&H0022900 cho GH0
   ARGENT), xếp sau cùng khi chia; trạng thái **`CHIA SANG PO NGOÀI CHỨNG TỪ`** (vàng), ghi rõ các PO trên chứng từ còn nhận bao nhiêu
   và phần dư đi PO nào. Luật chia (Y4) nay áp dụng cả khi dòng được chọn đã nằm trên nhiều PO.
3. **PO đã giao ≥ số đặt nhưng dung sai còn đủ chỗ** (S28 AMANDE J&H0009400: giao 1.794,8/1.783,173, tối đa 1.872,33, lô này 71,2) →
   `KHỚP (trong dung sai)` kèm ⚠ "PO đã giao ≥ số đặt — kiểm với kho xem lô đã nhập chưa"; `ĐÃ NHẬP KHO ĐỦ` chỉ còn khi Delivered đúng
   bằng lô này hoặc hết cả dung sai (trước đây dòng này bị ghi Invoice Quantity 0).
4. Kết quả lô 2350 (không thả INB cũ): 7 dòng KHỚP + GH0 `CHIA SANG PO NGOÀI CHỨNG TỪ` 235,267 + 1.183,892 + 38,341; thả kèm INB lô
   2301: UFT BLEU FRANCE J&H0009400 chỉ còn 102,337, phần dư 1.050,463 sang J&H0009700; K96 NOIR, F9W VERT cũng chia sang J&H0009700.
   Tổng vẫn 6.182,9 kg. Các bộ hồi quy không đổi.

---

## Thay đổi của v11.59 (30.12.2026) — trần dung sai tính lại theo % (ZMME ghi cao hơn mức SAP chặn vài gram)

Lô J&H Yubo **1C26TYY#00002350**: ba dòng điền **đúng bằng** `Over Tolerance Qty − Delivered Qty` của ZMME (GH0 ARGENT J&H0009400
235,274 → tổng 6.395,093; UFT BLEU FRANCE J&H0009400 522,438 → 3.365,187; GH0 J&H0009700 1.183,895) nhưng SAP vẫn báo
"Total qty. is over tolerant qty.". Lý do: ZMME ghi `Over Tolerance Qty` cao hơn mức SAP thật sự tính vài gram — 6.208,822 × 1,03 =
6.395,0867 (ZMME 6.395,093), 3.267,171 × 1,03 = 3.365,1861 (ZMME 3.365,187), 1.127,517 × 1,05 = 1.183,8929 (ZMME 1.183,895).

1. Khi đọc file inbound, mỗi dòng suy % dung sai từ `Over Tolerance Qty / Quantity` (làm tròn 0,1 %: 3 %, 5 %, 2 %…), tính lại trần
   = `Quantity × (1 + %)` bỏ phần lẻ sau 3 số thập phân, và dùng số **nhỏ hơn** giữa ZMME và số tính lại. Dòng `Unltd Overdelivery`
   giữ nguyên. Với lô trên: 6.395,086 / 3.365,186 / 1.183,892 → còn nhận 235,267 / 522,437 / 1.183,892.
2. Ghi chú ở các trạng thái `VƯỢT DUNG SAI`, `KHỚP (trong dung sai)`, `KHỚP (chia nhiều PO)` nêu rõ dòng nào bị hạ trần
   ("ZMME ghi 6395.093, 3 % của 6208.822 = 6395.086 — điền đúng bằng số ZMME sẽ bị SAP báo vượt").
3. Các bộ J&H Yubo 2326, Jin Sung, Ecotextile, ITL chạy lại không đổi (trần của chúng đúng bằng % hoặc đã thấp hơn).

---

## Thay đổi của v11.58 (28.12.2026) — J&H Yubo: PO khớp giá hết chỗ thì chia tiếp sang PO cùng Material; cân nặng / số bao; làm tròn đơn giá SAP

Lô **1C26TYY#00002326** (24.12.2026, PKL `PPS_PKL_SCAVI__JHYUBOVN_24.12.2026.xlsx`, 11 dòng, 534 kg, 30 bao, 100.906.416 đ). Ô PO ghi
3 mã (`J&H0021200 / J&H0020800 / J&H002070`), cùng số Material có ở cả `J&H0021200` (đơn giá đúng bằng hóa đơn: 174.825, 225.750,
207.900) lẫn `J&H0020800` (giá cũ 166.500, 215.000, 198.000). Trước v11.58: điểm +1 đơn giá làm chỉ dòng `J&H0021200` được chọn →
6 dòng **VƯỢT DUNG SAI** (UGW MARINE 100 kg vào PO 72 kg…), thêm **SAI GIÁ TRỊ lệch −3 đ** do SAP ghi đơn giá 173.946 (hóa đơn 173.946,15).

1. **Chia tiếp sang PO cùng Material (Y4 mở rộng).** Khi ô PO ghi nhiều PO, dòng được chọn (một PO, một Material) **không đủ chỗ**
   và các PO còn lại trên chứng từ có dòng **cùng số Material**, còn chỗ → mở thêm các dòng đó. Thứ tự lấp: PO có **đơn giá đúng bằng
   hóa đơn** trước, rồi PO cũ → mới như FIFO cũ. Trạng thái mới **`CHIA NHIỀU PO (KHÁC GIÁ)`** (vàng, không tính là khớp): ghi rõ
   PO khớp giá còn nhận bao nhiêu, phần dư sang PO nào với đơn giá nào, và PO ghi trên chứng từ mà inbound không có (`J&H002070`).
   Không coi là sai đơn giá (không tô đỏ / không báo "HÓA ĐƠN SAI GIÁ TRỊ") — buyer quyết định: tăng SL PO khớp giá hay chấp nhận
   lệch giá trên PO kia. Không đủ chỗ cả sau khi chia vẫn là `VƯỢT DUNG SAI`.
2. **Total Weight / Number of Packages** cho Yubo: vải bán theo kg nên Total Weight = chính cân nặng trên PKL (ghi "cân nặng trên
   PKL", không phải gross), Unit of Weight KG; Number of Packages = cộng cột `Số lượng (BAG)` (mẫu 12.2026; mẫu cũ không có cột này
   thì không ghi). Dòng chia nhiều PO thì chia theo tỷ lệ SL, phần lẻ dồn vào dòng cuối. Tổng lô: 534 kg · 30 bao đúng dòng `Tổng cộng`.
3. **Đơn giá SAP làm tròn.** Đơn giá PO trong dung sai 0,5 đ của đơn giá hóa đơn (173.946 ↔ 173.946,15) → thành tiền tính theo giá
   hóa đơn; thành tiền dòng cộng từ nhiều cuộn (mỗi cuộn làm tròn đến đồng) được phép lệch 0,5 đ × số cuộn; tổng tiền hóa đơn VND được
   phép lệch 0,5 đ × số dòng. Hết cảnh báo "lệch −3 đ".
4. Kết quả: 5 dòng KHỚP (giao thiếu) + 6 dòng `CHIA NHIỀU PO (KHÁC GIÁ)`; file INB 17 dòng điền đủ 534 kg · 30 bao; các bộ Jin Sung,
   Ecotextile, ITL chạy lại không đổi.

---

## Thay đổi của v11.57 (22.12.2026) — Jin Sung: ngắt trang trên PACKING DETAILS đảo chỗ mã vải / tên màu (JSPI-26299)

Lô **JSPI-26299** (22.12.2026, 9 dòng, 21.990 yds, 50 kiện, G.W 2.722,3 kg): RED OBSESSION JS-26070A (JSU0013000 4.722 + JSU0013100
7.052 = 11.774 yds, COLOR TOTAL 11.774) bị báo **LỆCH PKL** với "packing list 6428". Ở chỗ ngắt trang (kiện 13 → 14) sheet PA ghi
`JS-26070A` trên dòng YDS phía trên và `RED OBSESSION` ngay trên dòng kiện 14 — ngược bố cục thường (mã vải ở dòng kiện, màu ở dòng
YDS dưới). Bộ đọc v11.50 coi "RED OBSESSION" là mã vải mới nên tách màu này làm hai nhóm (6.428 + 5.346).

1. Ô cột A trên dòng kiện được phân loại **mã vải hay tên màu**: mã vải = có trong cột DESCRIPTION đầu sheet (`JS-6923B …`,
   `JS-26070A …`) hoặc trong các dòng hóa đơn, hoặc có dạng `XX-9999X`; còn lại là tên màu.
2. Dòng kiện mang tên màu → màu = ô đó, mã vải = mã đã ghi ở dòng YDS phía trên (nếu có) hoặc mã đang dùng; dòng YDS mang mã vải
   → ghi nhớ cho dòng kiện kế tiếp. Nhóm theo khóa mã vải + màu nên hai nửa gộp lại đúng 11.774 yds · 24 kiện · 1.344,2 kg.
3. Kết quả: 9/9 KHỚP; file INB điền 21.990 yds, 2.722,3 kg, 50 kiện (DEEP AUBURN và VS WHITE đóng chung kiện với màu đứng trước → 0 kiện, có ⚠).

---

## Thay đổi của v11.56 (22.12.2026) — So màu: đuôi "matching w <style>" xét trước luật tiền tố (J&H Yubo, HĐ 1C26TYY#00002301)

File SAP ZMME0032 (22.12.2026) có hai dòng cùng mã vải `F25-LCST-002` trên cùng PO: `MFKNSJSL0520061` màu `S4G ZELIG` và
`MFKNSJSL0520084` màu `S4G ZELIG MATCHING COLOR W F25-LCST-005`. Dòng hóa đơn ghi `S4G ZELIG matching w F25-LCST-005` nhưng
công cụ điền vào 061. Nguyên nhân: bảng điểm màu cho "một bên là tiền tố" **9 điểm** (`S4G ZELIG` là tiền tố của tên màu trên
hóa đơn) xét trước luật lõi màu + đuôi "matching" (chỉ 6 + 1 = 7 điểm) → 061 thắng dù 084 mới đúng đuôi.

1. Tách **đuôi "matching (color) w <style>"** ngay sau phép so giống hệt: cùng lõi màu + cùng đuôi (viết khác nhau "matching color w" /
   "matching w") → **10 điểm**, coi như giống hệt.
2. Một bên có đuôi "matching", bên kia không → các luật tiền tố / nằm trong / có trong mô tả bị **chặn ở 5 điểm** (đúng tinh thần Y7:
   "một bên có một bên không −1"). Nhờ vậy `…084` (10) thắng `…061` (5); file inbound chỉ có dòng không đuôi thì 5 điểm vẫn đủ khớp.
   Các cặp cũ không đổi: `UGW MARINE matching color w F25-LCST-004` ↔ cùng đuôi 10 · khác đuôi (F25-LCST-005) 4 · `ROSEWATER` ↔
   `ROSEWATER - WNLI0857429-E` 9 · `BLACK 19-4201TSX` ⊂ mô tả 8.
3. Bảng điểm ở mục "So màu" được cập nhật tương ứng. Hồi quy: ITL 3193, Jin Sung JSPI-26292 / -2, Ecotextile 5071 vẫn khớp toàn bộ.

---

## Thay đổi của v11.55 (16.12.2026) — Jin Sung: dòng phí C/O trên hóa đơn, kiện bỏ trống C/NO, màu gõ sai chính tả (JSPI-26292)

Lô **JSPI-26292** (15.12.2026, 10 dòng, 43.096 yds, 100 kiện, G.W 5.154,6 kg) báo **LỆCH GIÁ TRỊ** ở JSU0011700 TANGERINE ZING: hóa đơn
262 × 2,93 = 767,66 nhưng inbound tính 777,66. Nguyên nhân: hóa đơn có dòng riêng `JSU0011700 | CERTIFICATE OF ORIGIN FEE | | | 10`
(không số lượng) và SAP ghi 10 USD này vào **Surcharge Item** của dòng PO JSU0011700; bộ đọc v11.50 bỏ qua dòng không có số lượng.

1. **Dòng phí** — dòng có PO + thành tiền nhưng không có số lượng (và không có đơn giá, hoặc đơn giá = thành tiền) là **phụ phí**: cộng
   vào thành tiền của dòng hàng cùng PO (dòng SL lớn nhất nếu PO có nhiều dòng) và ghi `surcharge` để so với Surcharge Item của SAP
   (hóa đơn Jin Sung dùng `amountInclSur`); ghi chú nêu rõ tên phí và số tiền. PO không có dòng hàng → phụ phí mức tổng.
   Kết quả: 777,66 = 777,66, KHỚP. Dòng TOTAL (123.540,30) đã gồm phí nên tổng vẫn khớp.
2. **Kiện bỏ trống C/NO** — trên PACKING DETAILS, kiện 30 chứa lot 1 INVITNG VIOLET và lot 2 TANGERINE ZING; dòng lot 2 không ghi C/NO
   nên v11.50 bỏ mất cả nhóm TANGERINE ZING (không có trọng lượng / kiện). Giờ dòng kiện nhận theo cột YRDS có số; C/NO trống = lô
   tiếp theo trong CÙNG kiện (không đếm thêm kiện, ghi "đóng chung kiện 30 với màu đứng trước") → tổng vẫn 100 kiện, 5.154,6 kg.
   Dòng chung kiện ra 0 kiện kèm ⚠ để buyer quyết định ghi Number of Packages.
3. **Màu gõ sai** — packing list ghi `INVITNG VIOLET`, hóa đơn `INVITING VIOLET`: so màu cho phép sai 1 ký tự hoặc chứa nhau (≥ 5 ký tự)
   khi chia trọng lượng / kiện của màu cho các PO.

---

## Thay đổi của v11.52 (14.12.2026) — Ecotextile Vietnam (vải nội địa): HĐ GTGT PDF + CARGO RECEIPT Excel, điền trọng lượng / số cuộn

Bộ chứng từ **1C26TYY#00005071** (10.12.2026) của **Công ty TNHH Ecotextile (Việt Nam)** do Châu Anh gửi: hóa đơn GTGT (PDF, MISA
meInvoice) 2 dòng vải dệt kim `SMC-TR250831502-Q … 166 MARINE_ZV2602417B` 22,22 YD và `LM-TJ250336505-GK …` 447,43 YD, dưới mỗi dòng ghi
`PO NO.ECO0016200` và số phiếu `VL2612804`; phiếu **CARGO RECEIPT-BIÊN BẢN GIAO HÀNG** (Excel, sheet TOTAL + DETAIL) ghi theo bồn
(batch) với ROLL #, G.W./N.W. (LBS), số lượng YDS; file SAP ZMME0032 có cột Total Weight / Unit of Weight / Number of Packages. Hàng nội
địa: không vận đơn, không tờ khai. Trước đây bộ đọc chung đọc cargo receipt sai nhóm → cả 2 dòng LỆCH PKL.

1. **Hóa đơn** — vẫn đọc bằng bộ đọc chung cho HĐ GTGT (ký hiệu + số → `1C26TYY#00005071`, ngày, dòng hàng theo STT · ĐVT · SL · đơn giá
   · thành tiền, PO lấy ở dòng `PO NO.ECO0016200` ngay dưới). Chủ hàng `ECOTEXTILE` vào danh sách đã huấn luyện (hết cảnh báo ⚠).
2. **Cargo receipt** — nhận diện bằng `ECOTEXTILE` + `CARGO RECEIPT`; bảng theo tiêu đề `P.O.NO | FABRIC CODE | FABRIC | … | COLOR NO. |
   COLOR | BATCH NO. | CARTON # | ROLL # | G.W. (LBS) | N.W. (LBS) | SỐ LƯỢNG | UNIT`. Mỗi dòng = một nhóm: PO (`PO NO.ECO0016200` →
   ECO0016200), mã vải = cụm đầu cột FABRIC (`LM-TJ250336505-GK`, `SMC-TR250831502-Q`), màu, lô = "Bồn <BATCH NO.>", cuộn chi tiết lấy
   ở sheet DETAIL theo số bồn; LBS → kg (× 0,45359237, 2 số lẻ); số kiện = ROLL # (PACKAGES TOTAL trên phiếu = tổng cuộn). Số phiếu
   `TABLE #` (VL2612804) dùng để ghép với hóa đơn có ghi số đó (ngoài PO + mã hàng + màu).
3. **Ghép nhóm packing list ↔ dòng hóa đơn** — mô tả hàng trên HĐ GTGT đọc từ PDF có thể dính sang dòng kế (dòng 22,22 YD "nhìn thấy" cả
   mã `LM-TJ250336505-GK` của dòng sau) → luật mới chung cho mọi chủ hàng: nhóm bị nhiều dòng tranh nhau nhưng là lựa chọn **duy nhất** của
   một dòng khác thì nhường cho dòng đó. Kết quả: 22,22 ↔ bồn D61109749, 447,43 ↔ bồn D61109743.
4. **Trọng lượng + số kiện** (luật chung) — nhóm packing list có ghi kg/kiện (`gw`, `pkgs`) → dòng hóa đơn nhận G.W (kg) và số kiện của các
   nhóm khớp, chia theo tỷ lệ SL nếu nhiều dòng hóa đơn cùng trỏ về một nhóm; ghi `Total Weight` / `Unit of Weight` KG / `Number of
   Packages` trên inbound như Jin Sung (v11.50). `Bill of Lading`, `Custom Declaration` để trống (hàng nội địa).
5. **Kết quả** — 2/2 dòng KHỚP (trong dung sai): MFKNRBSL0222006 22,22 YD · 8,95 kg · 1 cuộn; MFKNSJSL0703019 447,43 YD · 179,41 kg · 9 cuộn
   (phiếu: 188,37 kg / 10 cuộn — lệch 0,01 kg do làm tròn từng dòng).

---
## Thay đổi của v11.51 (14.12.2026) — vượt dung sai bị che bởi lệch giá trị (Fujian Unitex, HĐ 77FZ12L021SAV)

- Lỗi: dòng 1SR0206SN SPICED CORAL / PO UNI0001600 (item 2620) giao 174 M, file inbound có sẵn 155. Công cụ báo `LỆCH GIÁ TRỊ`
  (thành tiền lệch 0,2) nên không hiện `VƯỢT DUNG SAI`; khi load lên SAP báo "Total qty. is over tolerant qty.".
- Nguyên nhân: ở `analyzeFab` (fab.js) điều kiện lệch giá / thành tiền đứng trước điều kiện vượt dung sai, nên dòng vừa lệch tiền
  vừa vượt mức `Over Tolerance Qty − Delivered` chỉ hiện lệch giá. Cách tính dung sai giữ nguyên (theo từng dòng PO, trừ Delivered,
  trừ phần hóa đơn trước cùng inbound đã lấy) — giống SAP.
- Sửa: xét `VƯỢT DUNG SAI` trước, ghi kèm phần lệch giá ("Ngoài ra: …"). Dòng vẫn nằm trong khung SAI GIÁ TRỊ nếu lệch tiền.
  Tiêu đề hóa đơn thêm thẻ đỏ "VƯỢT DUNG SAI n dòng — SAP sẽ chặn", log và sheet tổng hợp Excel cũng báo trước.

## Thay đổi của v11.50 (12.12.2026) — Jin Sung Global (vải Hàn Quốc): một file IN&PA + PA, điền thêm trọng lượng / số kiện

Lô **JSPI-26292-2** (10.12.2026, 10 dòng, 20.162 yds, 50 kiện, G.W 2.303,2 kg) của **Jin Sung Global Co., Ltd** gửi một file `.xlsx`
duy nhất: sheet `IN&PA` = COMMERCIAL INVOICE + PACKING LIST (cùng bảng `PURCHASE ORDER N0. | COLOUR | QUANTITY | UNIT PRICE | AMOUNT`,
mã vải `JS-26070A` / `JS-26070A(PRINT)` / `JS-6923B` ở cột không tiêu đề), sheet `PA` = PACKING DETAILS theo màu (mỗi kiện một dòng
R/No + dòng YDS; NET / GROSS kg, ROLL, YRDS; `COLOR TOTAL` cuối mỗi màu). Bộ đọc chung trước đây đọc ra 12 dòng, ngày `52.07.0000`,
không có packing list và báo SAI GIÁ TRỊ.

1. **Nhận diện** — file có `JIN SUNG` + `COMMERCIAL INVOICE` → mẫu riêng `JINSUNG` (chủ hàng "Jin Sung Global", đã huấn luyện).
2. **Hóa đơn** — số + ngày lấy ở các ô dưới "8. No. & Date of Invoice" (`JSPI-26292-2`, `DEC.10, 2026` → 10.12.2026); dòng hàng từ
   dòng tiêu đề `PURCHASE ORDER N0.` đến `TOTAL` (tổng SL / tổng tiền lấy ở dòng TOTAL); đơn vị YD, USD, giá đã gồm hết (không phụ phí).
   Hậu tố `(PRINT)` bỏ khi so mã vải với inbound (`FB 03953#JS- 26070A PRINTED`).
3. **Packing list theo màu** — sheet `PA` không ghi PO; một màu có thể chia cho nhiều PO trên hóa đơn (COCONUT WHITE = JSU0011000
   2.508 + JSU0011600 210 + JSU0012100 420 = 3.138 yds). Vì vậy SL packing list của màu được so với **tổng các dòng hóa đơn cùng mã
   vải + màu** (cơ chế `pkl.sumDoc`, trước chỉ dùng cho bộ đọc chung); cột "SL packing" trên báo cáo ghi tổng của màu.
4. **Trọng lượng + số kiện** — G.W (kg) và số kiện của màu chia cho các dòng hóa đơn theo tỷ lệ yds: trọng lượng làm tròn 2 số lẻ
   (phần dư dồn vào dòng lớn nhất, tổng vẫn đúng 2.303,2 kg); số kiện là số nguyên theo phần dư lớn nhất (tổng đúng 50 kiện). Ghi vào
   `Total Weight` / `Unit of Weight` = KG / `Number of Packages` của dòng inbound (nhận cột theo tên tiêu đề, file không có cột thì bỏ
   qua). Dòng có phần yds quá nhỏ chia ra **0 kiện** (JSU0011600 COCONUT WHITE 210 yds; JSU0012000 BLACK 157 yds) → ghi chú ⚠ để buyer
   tự quyết cách chia. `Bill of Lading` để trống: chứng từ chỉ ghi chuyến bay VJ879 12.12.2026, không có số vận đơn.
5. **Kết quả** — 10/10 dòng KHỚP (7 dòng vượt PO nhưng trong Over Tolerance Qty), tiền 44.915,20 USD khớp; file INB điền số/ngày
   hóa đơn, Invoice Quantity, Total Weight, Number of Packages cho 10 dòng.

---

## Thay đổi của v11.49 (10.12.2026) — hóa đơn ITL bỏ trống cột ĐVT → trang "không có dữ liệu" (HĐ 3193)

- Phản hồi: thả HĐ 1C26TVN#00003193 + PKL DBVN231109 + inbound 3193.xlsx lên trang thì không hiện gì (0 hóa đơn), các bộ khác chạy
  bình thường. Nguyên nhân: dòng hàng trên hóa đơn này **không có chữ ĐVT** — `1 Nhãn giấy đã in/ VCH101F // TRI0018900 480 542 260.160`
  (các hóa đơn ITL trước ghi `… Cái 882 996 878.472`), bộ đọc dòng hàng bắt theo `<ĐVT> <SL> <đơn giá> <thành tiền>` nên không nhận
  được dòng nào → hóa đơn không có dòng hàng → không tạo được bộ chứng từ, trang im lặng.
- `parseInvoice` (nhánh ITL): khi không bắt được theo ĐVT mà dòng có `//` hoặc PO SAP, lấy **3 số cuối dòng** nếu SL × đơn giá = thành
  tiền (sai số ≤ 0,1 %). Dòng ghi ĐVT vẫn đọc như cũ.
- Hóa đơn đọc được số/ngày nhưng **không nhận ra dòng hàng nào** nay báo rõ ở dòng nhận diện: "`<file>` (1C26TVN#…): không nhận ra dòng hàng
  nào trên hóa đơn — mẫu hóa đơn mới? Vui lòng liên hệ …" thay vì im lặng.
- Kiểm thử: HĐ 3193 → 4/4 KHỚP (VCH101F · TRI0018900 480, TRI0019300 1 519, TRI0020300 465, TRI0021500 65; Σ 1 370 718); dòng
  TRI0019300 lấy đúng 4 dòng inbound mã 54A2 (phần bù của HĐ 3149 đã lấy mã 2HMN); packing list khớp từng size; file INB 20 dòng.

## Thay đổi của v11.48 (05.12.2026) — ITL HĐ 3150: packing list gộp nhiều mã, carton không thuộc hóa đơn; sticker VSLB4S ghi theo mã màu

- Chứng từ: HĐ 1C26TVN#00003150 (01.12.2026, 1 dòng LB 6835 C/3 · TRI0018000 · 3 483 pcs) + PKL DBVN231053 (18 carton: 1 carton
  LB 6835 và 17 carton sticker `VSLB4S` của 8 PO khác, 112 420 pcs) + inbound 3150_1.xlsx. Lần đầu chạy: LỆCH PKL (PKL 13 110 vs HĐ 3 483).
- Nguyên nhân: `labelOf` không nhận `VSLB4S` là mã nhãn (không theo dạng `LB 5873` / `VCH101F`) nên 17 carton đó không tách nhóm,
  toàn bộ dòng size của chúng bị nối vào nhóm LB 6835 phía trước; các dòng `QD2 XS - 300 PCS` / `Q9Z …` được đọc như mã invoice
  nên size thật của LB 6835 (`XS - 300 PCS …`, không có mã) bị bỏ qua.
- **Mã nhãn chữ+số khác dạng** (`VSLB4S`): khi dòng đầu carton không có mã dạng `LB nnnn`, lấy token 4–8 ký tự có cả chữ và số
  (bỏ PO ScaF `TRI0018700`, mã `VN…`, kích thước thùng).
- **Mã màu toàn chữ trước size** (`QAX XS - 1,510 PCS`, `QBE`, `SFX`, `QPQ`…): sticker VSLB4S ghi mã màu thay cho mã invoice; nhận
  token 3 chữ làm mã khi nó lặp lại ≥ 2 dòng size trong nhóm (hoặc nhóm chỉ có 1 dòng size), trừ PCS/SET/CTN/PO… Size áo ngực bắt
  đầu bằng số (`30D`, `32AA`, `32D3`, `44DD`) nay đọc được ở dạng `<mã> <size> - n PCS`.
- **Mã trong Specification inbound** `…/2HMN#QAX-China/` nay lấy cả mã invoice (2HMN) và mã màu (QAX) để lọc / thu hẹp dòng inbound
  theo packing list; ghi chú "Inbound có N mã invoice…" chỉ liệt kê mã invoice.
- **Carton không thuộc hóa đơn**: sau khi đối chiếu, nhóm carton nào trên packing list không ghép với dòng hóa đơn nào → log
  "ℹ Packing list còn 17 carton / 112 420 pcs mã VSLB4S (PO …) không có trên hóa đơn này — thuộc hóa đơn khác, không tính vào đối
  chiếu" (cảnh báo, không đổi trạng thái).
- Kiểm thử: HĐ 3150 → KHỚP (inbound 3 483 = PKL 3 483 = HĐ, từng size khớp), Σ 2 486 862; HĐ 3149 (7/7), HĐ 819 không đổi;
  PKL ITL kiểu cũ (`54A2 XS - 100 PCS`) đọc như cũ.

## Thay đổi của v11.47 (05.12.2026) — ITL: packing list "Delivery Captured" mới + inbound có nhiều mã invoice cho cùng mã hàng (HĐ 3149)

- Chứng từ: HĐ 1C26TVN#00003149 (01.12.2026, 7 dòng) + PKL DBVN231069 (mẫu "Delivery Captured" mới của ITL) + inbound 3149.xlsx
  (500 dòng). Lần đầu chạy: tên chủ hàng `CTY TNHH MTV INTERNATIONAL TRIMMINGS &LABELS` bị báo "chưa huấn luyện", PKL chỉ nhận
  được 2/8 carton, 1 dòng LỆCH SL.
- **Tên chủ hàng:** mẫu ITL nhận thêm `INTERNATIONAL TRIMMINGS` (hóa đơn Viettel ghi tên đầy đủ, không có chữ ITL).
- **Mã nhãn có chữ đuôi** (`VCH101F`): `labelOf` cho phép một chữ cái sau phần số (`LB 5873`, `LB07780`, `VCH101F`), nên dòng đầu
  carton của VCH101F được nhận là nhóm mới — trước đây size của các carton này bị cộng nhầm vào nhóm LB 5749 / LB 07780 phía trước.
- **Bảng size kiểu mới** (chỉ áp dụng khi nhóm có dấu hiệu layout này): size ghi `<size TQ>/<size quốc tế>` — `7I2O 165/84A/XS - 7 PCS`,
  `170/88A/S MALL - 41 PCS` (chữ SMALL bị tách dòng), `B75 (适用 C70, D70, A75) /SMALL - 386 PCS`. Lấy phần sau dấu `/` cuối, nối mảnh
  chữ kế tiếp nếu thành SMALL / MED / LARGE, quy về XS/S/M/L/XL. Mã invoice (2HMN, 34Y5, 7I2O…) lấy từ token chữ+số 3–6 ký tự đầu
  tiên trong đoạn text kể từ dòng size trước (bỏ mã nhãn, số carton, mã VN…); không có thì để `?`.
- **Nhóm không chia size** (LB 5749 "2pc set", 14 566 pcs một dòng): lấy tổng carton làm SL packing list (trước đây PKL = 0, không so được).
  Dòng size không ghi mã invoice (`?`) không còn bị lọc rớt khi inbound có mã.
- **Inbound có nhiều mã invoice cho cùng mã hàng + PO** (VCH101F/TRI0019300: 4 dòng 2HMN = 1 426 và 4 dòng 54A2 = 1 519, hóa đơn
  1 426): nếu packing list chỉ có một phần mã → chỉ lấy các dòng inbound mang mã đó, phần còn lại thuộc hóa đơn khác (không điền
  số HĐ). Ghi chú "Inbound có 2 mã invoice cho mã hàng này (2HMN, 54A2) — chỉ lấy các dòng mã 2HMN theo packing list, bỏ 4 dòng mã khác".
  Trước đây dòng này LỆCH SL (inbound 2 945 vs HĐ 1 426).
- Kiểm thử: HĐ 3149 → 7/7 KHỚP, PKL khớp từng size (88VL top/bottom 63+63 = XS 126…), file INB 34 dòng, Σ 5 734 072 = hóa đơn;
  HĐ 819 / HĐ 750 (Inkava) không đổi; PKL ITL kiểu cũ (`54A2 XS - 100 PCS`, `LB 6742 XS - 100 PCS`) đọc như cũ.

## Thay đổi của v11.46 (01.12.2026) — PO đã nhận đủ mà hóa đơn vẫn ghi → "ĐÃ NHẬP KHO ĐỦ", không còn KHỚP (Inkava HĐ 819)

- Phản hồi: HĐ 1C26TKV#00000819 + ZMME0032 (01.12): PO 4500022228 hai mã ARN-SS27-011755 / 011885 Quantity 4, Delivered 4, Remain 0,
  Invoice Quantity 0 (file SAP xuất Invoice Quantity = Remain) — tool vẫn báo KHỚP và ghi Invoice Quantity 4 (quy tắc cũ "Delivered
  đúng bằng SL hóa đơn → hàng đã nhập kho trước, chỉ ghi số/ngày HĐ" của Celeb / Derun / AIM High).
- `analyzeFab`: sau khi định trạng thái, nếu đang KHỚP mà **mọi dòng PO đã ghép đều Delivered (+ phần hóa đơn trước) ≥ Quantity** (không
  Unltd, không chia theo size) → trạng thái **ĐÃ NHẬP KHO ĐỦ** (cần xem lại), Invoice Quantity ghi **0** (giữ số/ngày HĐ để file import
  không bị SAP từ chối vì vượt chỗ nhận), ghi chú "PO … đã giao … (không còn chỗ nhận) nhưng hóa đơn vẫn ghi … — hàng đã nhập kho
  trước đó (lô cũ / hóa đơn trước) hoặc hóa đơn trùng; KIỂM TRA LẠI VỚI KHO". Phần đã trừ `consumed` được trả lại cho dòng.
- Quy tắc Delivered = SL hóa đơn nhưng PO chưa giao đủ (Quantity > Delivered) vẫn như cũ (KHỚP + ghi chú). Dòng giao thiếu / trong dung
  sai trên PO còn chỗ không đổi.
- Kiểm thử: HĐ 819 → 39/41 KHỚP, 2 dòng ĐÃ NHẬP KHO ĐỦ, file INB hai dòng đó V = 0; HĐ 750 không đổi.

## Thay đổi của v11.45 (17.11.2026) — ID Label: cột Optional info không cố định (PO AVV0163600, style 562176)

- Phản hồi: form ID LABEL 562176 báo "15 mã trên PO không có dòng trên form" dù PO và form đều có. Nguyên nhân: form này chèn thêm
  thông tin ở cột F ("2PC"), màu ở G, size ở H — hồ sơ cũ đọc cứng F = màu, G = size nên khóa form thành `562176|2PC|K09`.
- `AVERY_ID_LABEL.plan`: lấy mọi ô "Optional info" (từ F tới cột trước Quantity) làm tập token; thử khóa cũ (style|F|G) trước, không
  có thì tìm dòng PO cùng style mà **màu và size đều nằm trong tập token** (đúng một ứng viên mới nhận). Nhãn báo cáo ghi đủ token
  (`562176-2PC-K09-XS`).
- Kiểm thử: AVV0163600 → 15/15, Σ 6 512 = Σ PO; AVV0136000 (307 dòng) kết quả không đổi (Σ 37 253 = PO).

## Thay đổi của v11.44 (16.11.2026) — order.html: tải hàng loạt

- Yêu cầu: một PO ra hàng chục form (AVV0160100: 13+ file P25T) → bấm tải từng file mất công. Từ 2 file kết quả trở lên, trên danh
  sách tải có thêm **"Tải tất cả (n file, một .zip)"** và **"Tải lần lượt từng file"** (click từng link cách 400 ms, trình duyệt có thể hỏi
  cho phép tải nhiều file).
- `zipStore(files)` trong `order.js`: gói các .xlsx kết quả thành một zip phương pháp *store* (không nén lại — .xlsx vốn đã nén), cờ UTF-8
  tên file (0x0800), ngày giờ DOS hiện tại; CRC32 dùng lại bảng sẵn có. Tên zip `Order forms - <PO…> - dd.mm.yyyy.zip`. `ST.outputs`
  giữ thêm `data` (bytes) và `po`.
- Kiểm thử: PO AVV0136000 + 3 form → zip 3 file, `zipfile.testzip()` sạch, từng .xlsx bên trong mở được; nút tải lần lượt ra đủ 3 file.

## Thay đổi của v11.43 (13.11.2026) — OCR nhiều luồng song song (PDF scan nhiều trang)

- Phản hồi: bộ Mainetti 10.11 (HĐ 34 trang + phiếu xuất kho 61 trang, cả hai "Microsoft: Print To PDF" từ ảnh, không có lớp chữ) nhận
  diện rất chậm. Đo trên máy 4 nhân: OCR tuần tự một luồng ~6,7 giây/trang (độ phân giải 2 hay 3 gần như không đổi thời gian; `eng`
  thay `eng+vie` nhanh hơn 33 % nhưng mất dấu tiếng Việt — không đổi) → 95 trang ≈ 11 phút.
- `ocrPdfPages` dùng `Tesseract.createScheduler()` với (số nhân CPU − 1, tối đa 4, `OCR_CFG.workers`) worker; luồng đầu là worker của
  `ocrWorker()` (dùng chung với OCR theo ô của Vanessa). Trang được vẽ tuần tự trên luồng chính, nhận dạng song song; giữ tối đa
  2 × số luồng trang đang chờ (mỗi canvas A4 ×3 ≈ 18 MB); canvas giải phóng ngay sau khi nhận dạng xong. Kết quả từng trang y hệt
  trước (cùng tham số, cùng `ocrWordsToItems`), chỉ khác thứ tự chạy. Dòng trạng thái ghi "xong k/N trang (n luồng, còn ~x giây)".
- Đo lại: 34 trang 77 giây (trước ~230), 61 trang 80 giây — trên Mac nhiều nhân sẽ nhanh hơn nữa.
- Lưu ý riêng bộ này: OCR đọc được mã hàng / số lượng / đơn giá / thành tiền nhưng số HĐ (chữ đỏ) mất trên nhiều trang, "tháng 11"
  đọc thành "tháng 1" ở vài trang, mô tả nhãn bị logo chìm MAINETTI che → tách hóa đơn và ghép inbound không tin được. Bộ đọc Mainetti
  (`readMainetti`, `readMainettiPxk`) vẫn chỉ chạy với PDF chữ (`!ocr`); cần file gốc từ VNPT (mã tra cứu trên hóa đơn) và phiếu xuất kho PDF gốc.

## Thay đổi của v11.42 (13.11.2026) — sửa gốc lỗi "trang không chạy": chờ tải xong trang rồi mới chạy mã

- Hộp báo lỗi v11.41 cho kết quả trên Safari 27 (macOS): `SyntaxError: Unexpected end of script (dòng 1865)` — mã trang chỉ có 1 865
  dòng trong khi thực tế 7 066 dòng → **mã bị cắt giữa chừng**, không phải lỗi cú pháp.
- Nguyên nhân (đua điều kiện trong bootstrap `index-src.html`): script khởi động nằm trước khối `#app-src` (cuối file, ~450 KB) và chạy
  ngay khi hai thư viện (blob) nạp xong — vài chục ms. Trên mạng nhanh/máy thử cả trang 4,2 MB đã về nên không sao; trên mạng
  chậm phần đuôi chưa tải, `textContent` của `#app-src` chỉ có phần đã về → chạy mã cắt cụt → SyntaxError → không gắn được sự kiện
  click / drop → "bấm upload hoặc kéo thả không chạy". Tái hiện được trên Chromium bằng máy chủ gửi file từng 64 KB (0,06 s/khúc).
- Sửa: `Promise.all([... thư viện ..., domReady])` với `domReady` = `DOMContentLoaded` (hoặc `readyState !== 'loading'`) — chỉ đọc
  `#app-src` khi trình duyệt đã phân tích xong toàn bộ trang. Sau sửa: máy chủ chậm → trang sẵn sàng, thả HĐ 750 → "Khớp toàn bộ".
- `order.html` không bị: mã nằm trong `<script>` thường, trình duyệt chỉ chạy khi đã nhận đủ.

## Thay đổi của v11.41 (13.11.2026) — bộ báo lỗi khởi động trang (trang "không chạy" khi bấm upload / kéo thả)

- Phản hồi: trang inbound bấm upload hoặc kéo thả không có phản ứng. Trên trình duyệt kiểm thử (Chromium mới) trang chạy đúng
  (thả HĐ 750 + ZMME → "Khớp toàn bộ"), mã inbound không đổi từ v11.39 → nguyên nhân ở phía trình duyệt / máy người dùng
  (bản cũ không chạy được PDF.js — cần ES2022, tức Chrome/Edge từ 2022; chính sách công ty chặn script `blob:`; mạng chậm;
  cache bản cũ). Trước đây các lỗi này **im lặng**: mã trang không chạy → không gắn được sự kiện click / drop.
- Thêm vào `index-src.html` một đoạn script nhỏ chạy trước mọi thứ (`window.__BOOT`): bắt `error` / `unhandledrejection` khi trang
  chưa sẵn sàng và hẹn 20 giây; nếu mã trang hoặc thư viện không chạy được → hiện hộp đỏ cố định dưới trang ghi rõ lỗi, số dòng,
  tên trình duyệt (userAgent) và cách thử (Ctrl+F5, Chrome/Edge mới, chụp màn hình gửi người phụ trách).
- Bootstrap kiểm tra `window.ExcelJS` và `window.pdfjsLib` tồn tại sau khi nạp (thư viện nạp nhưng không chạy được trên trình duyệt cũ
  → trước đây rơi vào TypeError khó hiểu); lỗi nạp thư viện hiện qua hộp này thay cho `alert`.
- Cuối `app-all.js`: `window.__BOOT.ready = true` và ẩn hộp — trang bình thường không thấy gì khác. Thêm favicon SVG nội tuyến (bỏ lỗi 404 favicon).
- Kiểm thử: trang bình thường → không hộp; giả lập mã trang lỗi (TypeError / SyntaxError) và thư viện hỏng → hộp hiện đúng thông điệp.

## Thay đổi của v11.40i (12.11.2026) — Adore Me: màu cho paper tag, style theo mẫu, alias chỉ khi thiếu

- `STYLE_RE = /[A-Z]{2}-\d{4,6}-[A-Z]{2,4}/` tìm trong Reference → Spec → Color (PO mới ghi `SCA057-BR-BAL-SW-14110-TPI`); form: cột Style / SKU qua `formStyle`.
- Cột `COLOR` của form ↔ `colorOf(it)` = phần 2 Spec (3 phần) hoặc Color trước "-"; nhiều ứng viên khác màu mà form không ghi màu → để trống + báo.
- `AM_ALIAS` chỉ dùng khi PO không có đúng Item Code. PO AV60006500 (12.11): tag 156/156, care 16/16, HTL 118/118.

## Thay đổi của v11.40h (12.11.2026) — Avery HK Adore Me order form (care / HTL / paper tag)

- `AVERY_HK_ADOREME`: detect mỗi sheet có nhãn `Item Code` (mã ở ô dưới) + tiêu đề `Quantity (pcs)` (+ `*Size`, `*Style No` / `STYLE ADOREME`, `PO#`,
  `*Item description`); ctx.sheets nhiều sheet. plan: bỏ sheet có PO# khác PO hiện tại; `AM_ALIAS` (AM-TAG-26-01 ↔ AM-MAIN-001); style PO = Reference trước
  `_` > Spec trước `/` > Color sau `-`; khóa size AZ + style (bằng hoặc tiền tố); PO không chia size (UNKNOWN) → không ghi, báo.
- PO AV60006500: HTL 78/78, care 16/16 (+2 dòng PO không có trên form), tag không điền.

## Thay đổi của v11.40g (12.11.2026) — r-pac: bảng thị trường; Armani: DATE / DELY DATE

- `RPAC_REGION` = {PANAMA 34, BRAZIL H6, CROATIA BDS, SEA MAPINDO, USADTC US, EUROPE HBE, CANADA CNH}; thị trường khác so `AZ(region) === AZ(mã)`;
  không khớp → loại mã đã thuộc thị trường khác. SMS 7933 vẫn 53/53, hết dòng nhiều ứng viên.
- `SILVER_ARMANI`: DATE = hôm nay (dd.mm.yyyy), DELY DATE = ETD PO (đổi "/" → ".") hoặc hôm nay + 21 ngày kèm ghi chú.

## Thay đổi của v11.40f (12.11.2026) — order form Silver Printing / Emporio Armani

- `SILVER_ARMANI`: detect sheet có "ARMANI ORDER FORM" + dòng tiêu đề (≤ 40) có `ITEM NO.`; mỗi cặp cột = ITEM NO + ô tiêu đề kế bên có chữ (DESCRIPTION) +
  `PCS` gần nhất bên phải; footer = dòng A bắt đầu `\d)` hoặc PRODUCTION LEADTIME; `items` = mã `GA\d{3}[A-Z]{2}\d{4}[A-Z]{2}` có sẵn. `options` → chọn
  sheet. plan: gộp PO theo mã sau `#`; mã có sẵn → PCS; chưa có → slot trống (item/desc/pcs đều trống) trái rồi phải; `over()` ghi đè PO# / DATE / DELY DATE.
- PO SLV0008000: 28 mã vào dòng 198–215 sheet From #001, Σ 567.574.

## Thay đổi của v11.40e (12.11.2026) — order form r-pac Haddad (SMS order file, Korean hang tag)

- `poRefOf(it)` = phần 2 của Spec 4 phần; `rpacRefOptions` → ref ứng viên trong PO, chọn sẵn theo token tên file; UI nhãn "Ref Haddad".
- `RPAC_SMS`: detect dòng tiêu đề (≤ 12) có `Order quantity` + `Item code` + `Color Code` + `US Size`; bỏ dòng Vendor ID = EXAMPLE; pool = dòng PO cùng ref
  và item có trên form; ứng viên = item (tiền tố Spec) · màu (phần 4) · `sizeKey` (phần trước "/", bỏ 0 đầu); thị trường: `RPAC_REGION` {EUROPE: HBE,
  CANADA: CNH} lọc thẳng, thị trường chưa biết → loại mã đã thuộc thị trường khác; nhiều ứng viên cùng SL → điền + ghi chú, khác SL → để trống + ⚠;
  mỗi dòng PO dùng một lần.
- `RPAC_KHT`: detect `QTY (PCS)` + `Ticket Item#` + `Korean colour` + `Korean size` (≤ dòng 6); `cmap` từ sheet danh mục (`COLOR`, `KOREA COLOR #`,
  `LACOSTE KOREA STYLE # wo`) khóa `style|kcol` và `|kcol`; ứng viên = item ⊂ phần 1 Spec · màu Lacoste · sizeKey.
- PO RPV0033400: SMS 7933 53/53, KHT 7867 10/10.

## Thay đổi của v11.40d (11.11.2026) — order form: Avery Lacoste care label (GBY)

- Hồ sơ `AVERY_LACOSTE_CARE`: ưu tiên sheet `Order form`; detect dòng tiêu đề (≤ 60) có `Item Code*` + `Style No*` + `quantity` cùng dòng; size =
  `Accessories(配件尺码）` > `SizeC` > `SizeK`. PO: Supp. Ref bắt đầu bằng item code hoặc Spec chứa; style = mã `[A-Z]{2}\d{3,4}` trước "/" trong Spec;
  nhóm item·style·size: `base` = Σ dòng không có `ADD\d*` cuối Spec, `extra` = dòng ADD (không cộng); Σ PO báo theo dòng gốc.
- Form AVV0151200 AH795: 8/8 trùng bản buyer điền (XXS = 0), 14 dòng ADD/ADD1 bỏ qua.
- r-pac Haddad (SMS order file, Korean hang tag form): form chi tiết theo PO Haddad · style · màu · size, PO SCAVI gộp (FC0524 962 = Σ 10 dòng form)
  → không điền từ PO được; chờ buyer xác nhận chiều xử lý.

## Thay đổi của v11.40c (11.11.2026) — order form: Corele V RFID sticker + PO phụ liệu Corele

- `readScaviPo`: tiêu đề nhận `Quantity` (không chỉ `Qty.`), thêm cột `Order No | Reference | Story` vào item; `PO No: AVV0155600` ghi gộp trong một ô.
- Hồ sơ `AVERY_CORELE_RFID`: detect dòng 1–3 có `Quantity* / SIZE* / COLOR* / STYLE*` (+ `PO*`, `BARCODE*`); plan: PO Supp. Ref/desc có RFID|STICKER,
  Spec `style_màuEN#màuVN` → khóa `AZ(style)|AZ(size)|colorKey(màuVN)` (bỏ dấu, Đ→D) + Order No; dự phòng so tiền tố màu khi Spec bị cắt (duy nhất).
- Form AVV0155600: 35/35 trùng bản buyer điền, Σ 14.041.

## Thay đổi của v11.40b (11.11.2026) — order form: size có ngoặc "L (14-16)" (PO AVV0156900)

- `parseSpec`: tách "-" ngoài ngoặc (`US-AW3-L (14-16)` → [US, AW3, L (14-16)]); size so theo `AZ` (`L1416` ↔ form "L 14-16"), dự phòng cột Size của PO
  ↔ chữ đầu size form khi duy nhất. Ô *LE style#* "154489 - 555328 COLOR AW3 JYT" → lấy số 6 chữ số có trong PO (555328).
- Form 555328 REGULAR AW3/JYT: XS 410 · S 883 · M 920 · L 315 · XL 52 = 2.580 = Σ PO; form 522866 không đổi.

## Thay đổi của v11.40 (11.11.2026) — trang `order.html` điền order form Avery từ PO SCAVI

- Thêm `src/order.js`, `src/order-src.html`, mục build trong `build.py`; link từ đầu `index.html`. Luồng đối chiếu inbound không đổi.

## Thay đổi của v11.39 (10.11.2026) — chia packing list vào inbound: số nguyên, chặn theo chỗ còn nhận (Inkava HĐ 761)

- `analyze` (khối `xMap`): `give(hs, take)` chia ba lượt — `remainOf` = Quantity − Delivered, rồi `roomOf` = Over Tolerance − Delivered, phần dư cuối
  vào dòng cuối (trước: mỗi dòng lấy đủ Quantity, dòng cuối lấy hết). `roundKeep(vals)` làm tròn số nguyên giữ tổng (phần lẻ lớn nhất +1) khi đơn vị
  dòng inbound là PC/PCS/PAA/SET/EA/ST/PR hoặc Quantity nguyên.
- Nhóm `xRows` có `partial` (chỉ ghi tổng giao): theo từng mã, nếu Σ setQty ≈ Σ remainOf → đợt cuối, setQty = remainOf (làm tròn); ngược lại dòng
  `setQty > roomOf` chuyển phần vượt sang dòng cùng mã còn chỗ (`moved`, ghi chú); hết chỗ thật → giữ để bước sau báo. `xCov` tính lại.
- HĐ 761: 0 dòng lẻ, 0 dòng vượt chỗ (trước: 8 + 1); HĐ 750/760 không đổi.

## Thay đổi của v11.38 (09.11.2026) — Inkava: cột TEAM · MO · % lệch

- `INKAVA_TEAMS` + `inkavaTeamFor(ref)` (tiền tố dài nhất thắng); `inkavaInfo(l, moIdx)` → `{team, mo, moNote, poQty = l.sumQty, diff, pct, check}`,
  team dự phòng từ Supplier Ref / mô tả dòng SAP (tên team nằm trong chữ: ARENA / HADDAD / MANMADE, DEC(ATHLON)). `INKAVA_TOL = 0.03`.
- `readMoIndex(ws)`: dòng 1 có `Purchasing Document`; cột MO = `Reference` nếu > 50 % ô dạng `MO\d+`, không thì quét cột khác; trả `{byPo: {PO: [{ref, refN, mo}]}, count}`.
  `classify` Excel: có `purchasing document`, không phải file PO SCAF-SCAX, có cột MO và **không** có `invoice quantity` / `invoice number` → `kind = 'mo'`
  (ZMME0018 có "Purchase Order Quantity" nên trước đây rơi vào `po` và làm `readPoWb` lỗi); file inbound có cột MO → `out.mo`. `KIND_NAME.mo`.
- `inkavaMoIndex(cInb)` gộp mọi file `mo` + `cInb.mo`; `inkavaMoFor(idx, po, ref)`: nhiều MO → lọc theo refN (bằng / tiền tố / token ≥ 4 ký tự).
- `run()`: `isInkavaGroup(g)` (supName / supTrained / fabName / fab.supplier có INKAVA) → `l.ink` cho từng dòng. `renderAll`, `buildSummaryWorkbook`
  (CHI TIET, cột 18–23, cột 22 `0.0%`), `writeInvoiceReport` (BAO CAO) thêm cột chỉ khi có dòng `ink`.

## Thay đổi của v11.37 (09.11.2026) — Inkava PO SAP: đơn vị PAIR (HĐ 750)

- `readInkavaPo`: `NUM` nhận thêm đơn vị `PAIRS?|PRS?|Cặp|Đôi|Cuộn|Tấm` (PAIR → `unitKey` → PAA). Trước đó HĐ 750 rơi về `headerOnly`
  ("Chưa có hóa đơn nào").
- HĐ 750: 2/2 `KHỚP (chia nhiều dòng)` — mã `AOMDOAP06` không có trong PO → `refAbsent` rỗng (không có mã cùng họ) → pool = cả PO (4 size cùng
  Material) → FIFO theo dòng, Σ 15.000 + 25.000.

## Thay đổi của v11.36 (09.11.2026) — packing list Excel ghi nhiều đợt giao (cột "đợt k", Inkava HĐ 760)

- `readPklx`: `C.dots` = các cột tiêu đề `đợt \d+` (có số) sau cột Quantity; khi có `dots` → `C.grpTot = q2` (tổng nhóm), `C.ship` = `Thực xuất` nếu có
  số, không thì 0. Mỗi nhóm (dòng đầu có tổng nhóm) nhớ `dots[k]`. Sau khi đọc xong, với mỗi đợt k có số: tạo bản sao các dòng của mọi nhóm với
  `sheet = tên sheet + ' · đợt k'`, `ship = dots[k]`, chia FIFO theo thứ tự dòng **sau khi bỏ qua** Σ dots[j<k] (phần các đợt trước), `inShip`
  = ship > 0, `partial` = ship < sum, `dot = k`; nhóm không giao đợt k → qty 0. `total` chỉ tính dòng gốc; trả thêm `dots`.
- `analyze` (chọn set): sheet ảo ` · đợt k` chỉ sinh **một** phương án `cột "đợt k" (n dòng)` (không thêm "bỏ dòng lọc ẩn"/"tất cả"); ghi chú
  partial nêu cột đợt và "tiếp sau phần các đợt trước".
- HĐ 760: 1/1 KHỚP, 28 dòng, Σ 19.551; Delivered Qty của SAP trùng cách chia đợt 1 (HĐ 747) → quy tắc FIFO theo dòng được xác nhận.
- Môi trường dựng bị khởi động lại: thư viện `src/vendor/` khôi phục bằng `src/extract.py` từ `index.html`; bộ hồi quy 32 bộ (lô 07.10) trong
  scratchpad đã mất — thay đổi lần này chỉ chạy khi packing list có cột `đợt`, các nhánh khác giữ nguyên.

## Thay đổi của v11.35 (08.11.2026) — mẫu riêng Phú Cường Plus

- `readPhuCuongPlus` / `readPhuCuongPlusPkl` (fab.js), hook PDF + Excel đặt trước Chỉ May Phú Cường; `TRAINED_SUPPLIERS` thêm `Phú Cường Plus`;
  bộ nhận diện Chỉ May Phú Cường loại trừ chữ PLUS.
- Set26 (HĐ 113/114/115 + 3 PKL + ZMME): 30/30 dòng đúng SKU, 3 lệch giá thật ở HĐ 113.

## Thay đổi của v11.34 (07.11.2026) — mẫu riêng Chỉ May Phú Cường

- `readPhuCuong` / `pcThread` / `readPhuCuongPkl` (fab.js); hook PDF trước Mainetti PXK, hook Excel sau Cheung Hing PKL; `TRAINED_SUPPLIERS`
  thêm `Phú Cường`; genpkl `splitByPo` gắn một file PKL vào nhiều hóa đơn theo PO.
- Set25: 8 HĐ Phú Cường đọc đúng, 29/29 dòng khớp hai file PKL (38 + 30 kiện) và 29/29 KHỚP inbound ZMME. Hồi quy 32 bộ không đổi.

## Thay đổi của v11.33 (06.11.2026) — Unitex mẫu không có cột CUSTOMER PO.

- `fabProfile`: `'UNITEX'` khi có `UNITEX` + `QUALITY P/N` (bỏ điều kiện `CUSTOMER PO`). `readUnitex`: `C.po` không có → quét cột có ô
  dạng `^[A-Z]{3}\d{7}$` trong 6 dòng dưới tiêu đề (cột CUSTOMER COLOR P/N). Số lượng không kèm đơn vị → M; ngày ô Date → parseDateCell.
- HĐ FJ20261027928: 2/2 KHỚP (giao thiếu). Hồi quy 32 bộ + set8/12/16/23 không đổi.

## Thay đổi của v11.32 (04.11.2026) — packing list Excel: cột "Quantity Ship" và nhóm giao một phần (Inkava HĐ 747)

- `readPklx`: chọn cột shipped theo thứ tự `Quantity Ship*` > `Thực xuất` > `Quantity` thứ hai (chỉ nhận cột có số); cột `Quantity` thứ hai
  còn lại = tổng nhóm (`C.grpTot`); dòng đầu nhóm = có số ở cột shipped hoặc cột tổng nhóm (nhóm giao 0 → không thuộc đợt). Mỗi dòng giữ
  `qtyPo`; nhóm có `ship < sum` → `partial`, chia `ship` FIFO theo thứ tự dòng của nhóm (`rw.qty` = phần được chia, dòng còn lại 0).
- `analyze`: `grpOk` chấp nhận nhóm `partial` / nhóm ship 0; set "theo nhóm Quantity shipped" chỉ lấy dòng `qty > 0`; ghi chú ⚠ khi
  `xRows` có dòng `partial` (kể cả khi tổng sau chia đã bằng hóa đơn nên không qua bước chọn set).
- HĐ 747: 11/11 KHỚP, Σ 190.921; HĐ 695 (set11) lên 34/34 (nhóm 2.342 của PO DUY0105800 nay theo cột tổng nhóm). Hồi quy 32 bộ +
  set 1–22 không đổi.
## Thay đổi của v11.31 (04.11.2026) — mã HĐ không có trong PO thì không ghép theo đơn giá (Inkava PO SAP, HĐ 729)

- **Lỗi:** HĐ `1C26TKV#00000729` (PO `4500019628`) có 3 mã `272A053`, `272A100`, `272A129` không có trong PO. Lọc theo mã tham chiếu
  (`refPick`) ra rỗng → công cụ quay về dò cả PO, điểm **đơn giá trùng** (+1) ghép nhầm sang dòng khác cùng giá (`272A053` @170.000 →
  dòng `272A054`; `272A129` @187.000 → chia vào `272A138` + `272A055`), ăn chỗ của dòng thật → `272A054`, `272A138` báo `VƯỢT DUNG SAI` oan.
- **Luật:** chứng từ có mã tham chiếu (`refTokens`) mà không dòng nào trong PO khớp, **trong khi PO có mã cùng họ** (token cùng độ dài,
  cùng 4 ký tự đầu, vd `272A052`/`272A054` với `272A053`) → mã thật sự không có trong PO: **không** quay về dò cả PO, báo `THIẾU DÒNG`
  kèm các mã cùng họ có trong PO. Mã không có "họ" nào trong PO (mã HĐ ghi khác hẳn Supplier Ref) vẫn dò như cũ.
- **Kết quả HĐ 729:** 6 `KHỚP` · 13 `KHỚP (giao thiếu)` · 3 `THIẾU DÒNG` thật · 10 `LỆCH GIÁ TRỊ` thật — 10 mã `271A…` (HD 0.2MM, SS27)
  hóa đơn ghi đơn giá **100.300 đ** trong khi PO trên SAP là **7.300–8.200 đ** (lệch 92.000–93.000 đ/cái, tổng 20.032.150 đ trên 217 cái); 3 mã thiếu dòng trị giá 14.917.500 đ — cộng lại đúng bằng chênh lệch 102.430.100 − 67.480.450.
  Bộ cũ (Inkava 636, Yubo 8Oct/1827, Thiên Gia 357, Chain Guan) không đổi.

## Thay đổi của v11.30 (03.11.2026) — packing list Excel: nhóm theo cột "Quantity shipped" (Inkava HĐ 730)

- `readPklx`: `C.ship` = cột sau `Quantity` có tiêu đề `Quantity shipped` / `Quantity` / `Thực xuất`; giá trị ô công thức lấy `.result`
  (`cellV`). Dòng có số shipped mở nhóm (`grpHead = {hid, ship, sum}`); mỗi dòng ghi `ship`, `inShip` (= dòng đầu nhóm đang hiện), `grp`.
- `analyze` (xMap `sets`): thêm phương án `"sheet" (theo nhóm cột Quantity shipped, N dòng)` = các dòng `inShip === true`, chỉ khi mọi
  nhóm có `sum == ship` (hoặc nhóm ẩn); đặt trước phương án "bỏ dòng lọc ẩn" để được ưu tiên khi cùng khớp tổng.
- HĐ 730: PO DUY0106100 42 dòng = 9.636 (trước 21 dòng = 5.938); 8/8 KHỚP. Hồi quy 32 bộ + set 1–21 không đổi.

## Thay đổi của v11.29 (30.10.2026) — nhiều dòng hóa đơn cùng mã khác đơn giá (Inkava HĐ 717)

- `analyze` (luồng trimming / Inkava): `sameCodeOtherPrice` — có dòng khác cùng PO + cùng mã nhưng khác đơn giá → `R.hit` chỉ giữ dòng
  inbound có `price === it.price` (`R.byPrice`), như `priceNarrow` của Thiên Gia.
- Packing list Excel (`xMap`): thêm bước nhóm theo `norm(spec || ref || color)`; đúng một nhóm có tổng = SL dòng → lấy nhóm đó (ghi chú
  "gộp N nhóm Spec — đã lấy đúng nhóm …"). Khóa Material + Size + Spec chấp nhận Spec packing list là tiền tố của Spec inbound (hoặc ngược
  lại) khi chỉ có một ứng viên.
- HĐ 717: 2/2 KHỚP, 10 dòng, Σ 13.820. Hồi quy 32 bộ + set 1–21 không đổi.

## Thay đổi của v11.28 (28.10.2026) — Inkava: dòng hóa đơn đơn vị SET

- `parseInvoice` (app-all.js) `reQty`: thêm `SET|Sets?|Bộ|Cuộn|Tấm|Đôi|KG|M` trước ba số SL ĐG TT — trước đây dòng care label tính theo SET
  bị bỏ qua, file INB thiếu 18 dòng của 3 PO. HĐ 709: 8/8 KHỚP, 51 dòng, Σ 66.085. Hồi quy 32 bộ + set 1–17 không đổi.

## Thay đổi của v11.27 (27.10.2026) — Avery khách Lacoste: PO khách trơn, mã nội bộ chữ, nhiều mã ứng viên

- `readAveryVat`: PO khách không có `/` (`AVV0128700`), mã nội bộ `[A-Z]{2}\d{6}[A-Z]` (CB592682A), tên hàng đứng riêng một dòng
  (`FG001T`), mã trong mô tả giữa `..` (`PSR7501T`); `altArticles` = các mã còn lại. `analyzeFab`: pool theo `artHit(article)` **hoặc** một
  trong `altArticles`. `readAveryDn`: mã nội bộ bất kỳ (`\S+`), PO không có `/`; dòng `;JOBID:…` 7 trường không phải size → nhóm tổng.
- Lacoste: HĐ 1 dòng 49.709 = DN; chưa có inbound để kiểm bước ghép. set16 27/27, set17 15/15 không đổi.

## Thay đổi của v11.26 (27.10.2026) — Avery khách Haddad: PO khách số đơn-mã màu, DN có SHIP SET, token đuôi

- `readAveryVat`: mảnh PO khách dòng dưới `^(\d+)[\/-]([0-9A-Z]{2,7})` (`48126-UGW`) → order `948126`, poNum `UGW`. `readAveryDn`: dòng đầu
  cho phép cột SHIP SET (`(?:\d+\s+)?`), mảnh PO ghép tới 3 dòng gồm chữ (`948132-70V`), dòng size 2 trường `; size : SL` hoặc 3 trường
  `;màu:size:SL`, dòng không chia size → nhóm tổng (`addGroup(c, '', '', qty)`). `refPick`: `tokEq` — hai token số ≥ 4 chữ số khớp khi
  trùng đuôi (`948126` ~ `8126`). Kết quả 15/15; set16 (Lands' End) vẫn 27/27; hồi quy không đổi.

## Thay đổi của v11.25 (27.10.2026) — Avery Dennison + tách dòng theo size của packing list + chốt bù 8 số

- Mục AD; `expandBySizes`; quy ước số HĐ GTGT `KÝ HIỆU#` + 8 chữ số áp dụng cho tất cả (đã sẵn trong mọi bộ đọc, ghi vào tài liệu).
  Hồi quy 32 bộ + set 7–15 không đổi.

## Thay đổi của v11.24 (23.10.2026) — Mainetti ghép inbound theo model + S/V + size + SKU

- Mục MT phần ghép inbound; cột SKU / DSM / Customer Articel Code trong readInbRows; refPick xét thêm các cột này. Hồi quy không đổi.

## Thay đổi của v11.23 (23.10.2026) — Mainetti + tách PDF nhiều hóa đơn

- Mẫu riêng Mainetti (mục MT), cơ chế `kind: 'multi'` tách một PDF thành nhiều hóa đơn. Hồi quy 32 bộ + set 7–13 không đổi.

## Thay đổi của v11.22 (23.10.2026) — Vanessa scan: OCR từng ô bảng + sửa size theo inbound

- `ocrTableRows` / `ocrCellWorker` (app-all.js), `readVanessa` / `fixOcrSizes` (fab.js), TRAINED_SUPPLIERS + Vanessa. Hồi quy 32 bộ:
  VANESSA từ ❌ → ✅ (20/32), các bộ khác và set 7–13 không đổi.

## Thay đổi của v11.21 (23.10.2026) — B&B Apparel, Pioneer Elastic (mẫu riêng), Premier (bộ đọc chung)

- `readBnB` (`isBnBText`: B&B APPAREL + COMMERCIAL INVOICE + CALL LOT): một dòng/bảng, mô tả tới ")" rồi màu (+ mã số); không size →
  splitSize theo inbound. `readPioneer` (`isPioneerText`: USD/100M + ELASTIC WEBBING + HET…): giá/100, `PLUS SURCHARGE` cộng vào thành
  tiền (`amountInclSur`), màu tách bằng `pioColor` (bỏ mã style `[A-Z]{2}\d{4}[A-Z@]*`, Material `[A-Z]{8}\d{7}`, mã hàng dạng `a/b`),
  `pklKey = PO|mã|màu`, `pklNo` = số HĐ; `readPioneerPkl` (PACKING LIST + dòng `HET… … 247M`) → genpkl cùng profile, nhóm theo lô HET.
- Bộ đọc chung HĐ GTGT: số HĐ `Số (Invoice No.) : 00001698` (không bắt "1" của `Serial No.) : 1C26TPM`), ngày `Ngày (day) … tháng (month)
  … năm (year)`.
- Kiểm thử: B&B 5/5, Premier 30/30, Pioneer 19/19 trùng file điền tay; Pioneer cũ 5/5 + 1 LỆCH GIÁ TRỊ thật; hồi quy 32 bộ + set 7–12 không đổi.

## Thay đổi của v11.20 (22.10.2026) — Inkava phụ liệu: mã bị in tách, size UNKNOWN, làm tròn packing list

- `parseInvoice` dạng B (Inkava): `joinSplit` ghép `ALABPRW V0548002` → `ALABPRWV0548002` trước khi bắt mã (`codesIn`).
- `readPklx` và `sz()` trong `analyze`: size `UNKNOWN` → rỗng, nên packing list không có cột Size (DUY0105800) hoặc ghi UNKNOWN
  (DUY0105500) vẫn khớp dòng inbound theo Material + Spec; trước đây xMap không trúng → rơi về Invoice Quantity sẵn trong file thô.
- Làm tròn 3 chữ số: `setQty`, `xCov`, `pklTotal`, `pklSize` (tổng dòng lẻ 1388,456 + 120,272 + 58 + 159,272 = 1725,9999…).
- Packing list ≠ hóa đơn nhưng `hit.length === 1` → `setQty = it.qty`, ghi chú "Inbound chỉ có một dòng cho mã này — ghi theo hóa đơn";
  trạng thái `LỆCH PKL` (inbound khớp hóa đơn, packing list lệch) thay vì `LỆCH SL`.
- Bộ thử HĐ 695: 33 KHỚP + 1 LỆCH PKL; hồi quy 32 bộ + set 7–10 không đổi.

## Thay đổi của v11.19 (21.10.2026) — mẫu riêng Kiyohara + PO hệ cũ theo số thứ tự + chia nhiều dòng cùng PO

- Mẫu riêng Kiyohara (mục K). `poBySerial`; onePoByArtColor tính chỗ gộp theo PO và bỏ qua màu khi inbound không ghi; FIFO hai lượt
  số nguyên cho nhiều dòng cùng PO.

## Thay đổi của v11.18 (20.10.2026) — mẫu riêng Inkava PO SAP số thuần + dò theo tập token mã tham chiếu

- Mẫu riêng Inkava PO SAP (mục IP): gom dòng theo STT qua nhiều trang, `refTokens` / `refPick` trong `analyzeFab`. Hồi quy 32 bộ +
  Inkava gia công không đổi.

## Thay đổi của v11.17 (14.10.2026) — mẫu riêng Fujian Unitex

- Mẫu riêng Fujian Unitex (mục U): hóa đơn Excel số lượng kèm đơn vị, đơn giá kèm tiền tệ, surcharge theo dòng đã gồm trong thành tiền.
  Hồi quy 32 bộ lô 07.10.2026 không đổi.

## Thay đổi của v11.16 (13.10.2026) — Inkava gia công + chia sẻ phần còn nhận giữa các hóa đơn

- Mẫu riêng Inkava gia công (IG). `preConsumed` giữa các hóa đơn cùng file inbound; `supHit` theo "chứa"; ghi chú VƯỢT DUNG SAI nêu phần
  hóa đơn trước đã lấy.

## Thay đổi của v11.15 (13.10.2026) — gộp hóa đơn kể cả khác file inbound + tự chạy lại khi đổi ô tick

- Gộp INB áp dụng cho mọi hóa đơn đang chọn, nối các file inbound cùng mẫu cột (mục M). Đổi ô tick xuất file → chạy lại ngay.
- Kiểm thử: 2 hóa đơn Best Pacific với 3 file ZMME rời → một file `INB_GOP` 4 dòng; tick ô gộp sau khi đã có 2 file riêng → tự chạy lại ra file gộp.

## Thay đổi của v11.14 (13.10.2026) — mẫu riêng Best Pacific PDF + gộp hóa đơn vào một file INB

- Mẫu riêng Best Pacific PDF (mục B): số lượng theo mét (Usable Length) thay vì kg; Material SAP từ cột Cust.No.
- Tùy chọn gộp các hóa đơn dùng chung inbound vào một file INB, nhân dòng khi nhiều hóa đơn giao cùng dòng PO (mục M).

## Thay đổi của v11.13 (09.10.2026) — lô huấn luyện 32 bộ: 4 mẫu riêng mới + 5 luật chung

- Mẫu riêng Chuangjie, Yibei, Luen Hing, Hoa Nghiêm (L2); `techworkPkl()` dùng chung.
- Luật chung: hàng đã nhập kho trước; đổi dòng theo số lượng; PO hệ cũ / dòng không PO dò theo mã + màu ưu tiên PO chưa có trên hóa đơn;
  tên chủ hàng theo Partner Name; từ khóa WINNER; số HĐ scan `E 26162` (L1).

## Thay đổi của v11.12 (09.10.2026) — mẫu riêng Cheung Hing + giữ dòng CẦN KIỂM TAY + lọc đơn vị

- Mẫu riêng Cheung Hing (mục H). Luật chung: lọc dòng inbound theo đơn vị của chứng từ (H2); dòng `CẦN KIỂM TAY` giữ trong file INB
  với số/ngày hóa đơn (H3); phụ phí dòng riêng so với Σ `Surcharge Item` khi chứng từ không cộng phụ phí vào dòng (H4).

## Thay đổi của v11.11 (09.10.2026) — mẫu riêng Suzhou Celeb + PO giao vượt không giới hạn

- Mẫu riêng Suzhou Celeb (mục S): hóa đơn Excel có dòng phụ phí riêng, packing list Excel theo lô, ngày tháng viết sai chính tả.
- Cột `Unltd Overdelivery = X` của inbound → bỏ kiểm dung sai cho dòng đó (S5); ghi chú khi `Delivered Qty` đã bằng SL hóa đơn.

## Thay đổi của v11.10 (09.10.2026) — mẫu riêng Carvico + cột "Chủ hàng" + Partner Name theo PO

- Mẫu riêng Carvico (mục R). Luật dò không PO mở rộng cho mẫu riêng; packing list rời của mẫu riêng gắn theo profile + số PKL.
- Bảng hóa đơn thêm cột **Chủ hàng** (tên + mẫu riêng / bộ đọc chung / *chưa huấn luyện*), tính ngay khi ghép bộ (G12).
- Partner Name chỉ xét theo PO của hóa đơn; nhiều partner trong file → không kết luận (G12). Tên người bán bộ đọc chung cắt gọn.

## Thay đổi của v11.9 (09.10.2026) — mẫu riêng Capital Tricot

- Thêm mẫu riêng Capital Tricot (mục C). Chủ hàng vải PDF đầu tiên có mẫu riêng; móc nối trong `classify` đứng trước
  Thiên Gia và bộ đọc chung, chỉ áp dụng cho PDF có lớp chữ.
- Huấn luyện lại theo từng bộ chứng từ buyer gửi (hóa đơn + file inbound đã điền tay làm đáp án); các chủ hàng khác sẽ
  bổ sung dần theo cùng cách.

## Thay đổi khác của v11

- Bỏ tự điền FIFO khi nhiều dòng inbound cùng điểm nhưng khác Material (trước đây ghi theo dung sai từng dòng — sai).
- File inbound có công thức dùng chung (Hing Yip cột Y): ô công thức được ghi thành giá trị trước khi xoá
  dòng, tránh lỗi "Shared Formula master must exist" khi tạo file INB.
- Tiêu đề inbound chấp nhận `Supplier Mat. No.` / `Supplier Material Number` (thay cho `Supplier Ref`)
  và `Input Quantity` (thay cho `Invoice Quantity`).
- Đơn vị: thêm `Y`, `PRS/PAIR/PAA`, `DZ/DOZ`, `SET`, `PIECE`.
- Mã PO SAP dạng 2 chữ + 8 số (`CH10034200`) được nhận.
- Ngày kiểu Mỹ `09/17/2026` → 17.09.2026; tên tháng viết sai (`Agu`, `Septenber`) vẫn hiểu.


## Thay đổi của v11.53 (16.12.2026) — Order form: nhận form Avery "RFID sticker 34x54mm" (Corele)

- Form `RFID sticker 34x54mm-AVV0177100/AVV0181100.xlsx` bị bỏ qua ("không nhận ra PO SCAVI hay form mẫu"): hồ sơ `AVERY_CORELE_RFID` chỉ tìm dòng tiêu đề `Quantity* | … | STYLE*` trong 3 dòng đầu, form mới có 2 dòng tên form + GLID nên tiêu đề nằm ở dòng 4 (gộp với dòng 5 `YEAR* / PRICE*`). Nay tìm trong 12 dòng đầu, các cột SIZE / COLOR / STYLE phải cùng dòng tiêu đề với Quantity.
- Style form có hậu tố mà PO không ghi: form `L2103-1` ↔ Spec PO `L2103_BLACK#ĐEN` → ghép khi PO chỉ có một style cùng tiền tố và cùng size + màu Việt.
- Thông báo "Chưa có form mẫu" liệt kê đủ các hồ sơ hiện có (trước chỉ ghi 2).
- Kiểm tra: AVV0177100 Σ form 1.695 = Σ PO (6 dòng form không có trên PO ghi 0); AVV0181100 Σ form 7.797 = Σ PO (2 dòng 31141-1 size 90A ghi 0).

## Thay đổi của v11.54 (16.12.2026) — Order form RFID sticker Corele: Spec PO dùng "-" giữa style và màu

- PO AVV0168500 ghi Spec `B010112S-Navy#Xanh navy` (gạch ngang thay cho `_`), công cụ lấy cả chuỗi làm style nên 12 dòng form đều "không có trên PO" (Σ form 0).
- Style trên Spec nay lấy theo style dài nhất của form mà Spec bắt đầu bằng nó + dấu ngăn (`-`, `_`, khoảng trắng, `#`), giữ đúng style có gạch như `31141-1`. Không khớp style nào của form thì cắt ở `_`, rồi ở `-` đầu tiên.
- Kiểm tra: AVV0168500 Σ form 3.143 = Σ PO (12/12 dòng); AVV0177100 1.695 và AVV0181100 7.797 không đổi.

## Thay đổi của v11.55 (16.12.2026) — Order form RFID sticker Corele: ghép theo màu tiếng Anh qua sheet phụ của form

- PO AVV0187800 (pack 6 màu, style 02268 / 07144-1): màu tiếng Việt sau "#" của Spec khác tên trên form ("Hồng" ↔ "Hồng Pastel", "Vani" ↔ "Trắng Kem", "Xanh Ice" ↔ "Xanh Pastel", "3 Xanh đậm" ↔ "3 Xanh Navy"), dòng "Hint of Mint" không có "#" → nhiều dòng form không ghép được.
- Form Packaging gửi luôn có sheet phụ (`Sheet2`: PO No | Năm sx | Barcode | Kind | Brand | Style | COLOR | MÀU | SIZE …) nối barcode với màu tiếng Anh, khớp đúng phần màu Anh của Spec PO. Nay ghép trước theo style · size · màu tiếng Anh (barcode của form → COLOR ở sheet phụ; không có barcode thì theo style · size · MÀU), không được mới dùng màu tiếng Việt như cũ.
- Kiểm tra: AVV0187800 50/50 dòng, Σ form 3.213 = Σ PO; AVV0168500 3.143, AVV0177100 1.695, AVV0181100 7.797 không đổi.

## Thay đổi (21.12.2026) — Order form care label Lacoste: style dạng số-chữ-số trong Spec PO

- PO AVV0190000 (B'Lao Sport, Men) ghi Spec `Care label FGUW/5H9002/FGUW_the hien Size`: style `5H9002`, `6H7982`, `5H6782`, `6H9021` mở đầu bằng số. Quy tắc cũ chỉ nhận style dạng `AH795` (2 chữ + 3–4 số) nên mọi dòng PO có style rỗng, 32 dòng form đều ghi 0 (Σ form 0).
- Style nay lấy là đoạn ngay sau item code (FGUW), trước dấu `/` (ngăn bằng khoảng trắng, `/`, `_` hoặc `-`); không được thì dùng quy tắc cũ. Dòng `… ADD`, `… ADD1`, `… ADD2` vẫn không cộng.
- "Mã trên PO không có dòng form" chỉ báo nhóm có dòng gốc: dòng `FGUW ADD2` (nhãn 77x35, không có size) không bị báo nữa.
- Kiểm tra: AVV0190000 21 dòng có số, 11 dòng không có trên PO ghi 0, Σ form 119.326 = Σ PO dòng gốc (bằng số nhãn tearable của PO). Spec cũ `CARE LABEL FGUW AH795/FGUW` vẫn ra style AH795.
