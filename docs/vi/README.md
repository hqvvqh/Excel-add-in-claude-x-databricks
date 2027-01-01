<div align="center">

<img src="../../pane/icons/icon-80.png" width="64" alt="">

# Claude x Databricks

**Dành thời gian để phân tích, không phải để chép số.**<br>
Cập nhật báo cáo Excel từ Databricks bằng một nút, rồi hỏi Claude ngay trong cùng một khung.

[Trang web](https://hqvvqh.github.io/Excel-add-in-claude-x-databricks/vi/) · [Tải về](../../../../releases/latest/download/Claude-x-Databricks.zip) · [Cài đặt](install.md) · [Hướng dẫn sử dụng](user-guide.md) · [Hỏi đáp và xử lý lỗi](faq.md) · [English](../../README.md)

</div>

![Phim ngắn về add-in. 1: bấm một nút, các dòng của tháng mới đi từ Databricks vào bảng, và biểu đồ đổi theo. 2: báo cáo mỗi tháng một cột có thêm cột mới, và các ô tổng cộng thêm tháng đó. 3: câu hỏi gõ ngay cạnh ba dòng số được đưa vào khung chat, và Claude cho biết miền nào không đạt ngân sách. 4: Claude tìm thấy ngân sách mới hơn trong một file khác đang mở. 5: một thẻ hiện số cũ và số mới trước khi ô thay đổi, và Undo trả lại như cũ.](../images/demo.vi.gif)

<div align="center"><sub>Mọi tên và số liệu trong hình đều là ví dụ.</sub></div>

<br>

Tuần nào, tháng nào cũng vậy: chạy từng câu truy vấn trong Databricks, chép kết quả vào từng sheet, rồi mới bắt đầu xem được con số.

Claude x Databricks lo phần đầu đó cho bạn. Bạn liên kết mỗi bảng hay báo cáo với câu truy vấn của nó một lần. Từ đó chỉ cần mở file và bấm **Run**: số mới đi thẳng vào đúng ô, công thức vẫn còn nguyên. Claude ở ngay bên cạnh, sẵn sàng giải thích con số, vẽ biểu đồ hoặc tìm lỗi công thức.

Đây là add-in miễn phí, mã nguồn mở cho Excel trên Windows, dùng tài khoản Claude của chính bạn. Bạn không cần biết SQL, không cần macro, không cần quyền admin.

Các nút trong add-in bằng tiếng Anh, còn bạn cứ hỏi bằng tiếng Việt.

## Add-in giúp gì cho bạn

<table>
<tr>
<th width="33%">Hỏi bằng lời bình thường</th>
<th width="33%">Cập nhật bảng bằng một cú bấm</th>
<th width="33%">Điền báo cáo theo mẫu riêng</th>
</tr>
<tr>
<td><img src="../images/approve.png" alt="Thẻ hỏi có ghi đè 9 ô không, với số cũ và số mới đặt cạnh nhau"></td>
<td><img src="../images/auto-tables.png" alt="Danh sách bảng với kỳ dữ liệu và nút Run all 3 tables"></td>
<td><img src="../images/auto-ranges.png" alt="Thẻ Auto ranges sau khi chạy: đã thêm một tháng mới và điền 6 ô"></td>
</tr>
<tr>
<td valign="top">Giải thích một sheet, tìm lỗi, lập bảng hay vẽ biểu đồ. Bạn xem số cũ và số mới <b>trước khi</b> ô nào bị ghi đè, và có thể hoàn tác.</td>
<td valign="top">Gắn một bảng Excel với một câu truy vấn Databricks, chỉ làm một lần. Tháng sau chọn kỳ rồi bấm <b>Run</b>. Công thức của bạn vẫn còn nguyên.</td>
<td valign="top">Không phải bảng Excel, mà mỗi tháng một cột, xen kẽ các dòng cộng? Claude thiết lập một lần. Sau đó bấm <b>Run</b> là số vào đúng ô, và tháng mới có cột riêng.</td>
</tr>
</table>

Cả nhóm đều bấm **Run** được: thiết lập nằm trong file, nên đồng nghiệp mở cùng file là có.

![Một thẻ hỏi có thêm cột cho 2026-11 trước cột Total không. Thẻ cho thấy công thức nào được chép và tổng nào sẽ gồm cả tháng mới.](../images/range-month.png)

**Số nằm ở file khác?** Mở thêm file đó, và mở khung chat trong đó. Claude đọc được file ấy trong lúc bạn vẫn ở báo cáo của mình, và mang về những gì bạn cần. Claude chỉ sửa file mà bạn đang hỏi, và file nào không muốn cho đọc thì bạn tắt đi.

![Hai file đang mở. Trong Sales report.xlsx, Claude so ngân sách với file Budget 2026.xlsx và tìm ra một số khác nhau. Nút hình mắt xích trong ô nhập cho biết Claude đọc được một file khác.](../images/other-files.png)

**Cần đưa vào bài trình bày?** Cứ nhờ Claude làm slide. Claude đưa biểu đồ vào file PowerPoint bạn đang mở, lấy kết luận làm tiêu đề. Các slide có sẵn vẫn giữ nguyên.

![Trong chat, Claude đã thêm slide 4 vào Board pack.pptx. PowerPoint hiện slide đó: tiêu đề nói South không đạt ngân sách, kèm biểu đồ lấy từ Excel và ba lý do ngắn.](../images/powerpoint.png)

**Việc lớn, nhiều bước?** Nếu bạn muốn, Claude cho xem [kế hoạch trước](user-guide.md#xem-kế-hoạch-trước), rồi hiện danh sách việc nào đã xong, việc nào tiếp theo. Bạn vẫn nhắn thêm được trong lúc nó làm, hoặc cứ làm việc khác: xong thì Windows báo cho bạn.

**Gói Claude hết hạn mức?** Vòng tròn nhỏ dưới ô nhập cho biết bạn đã dùng bao nhiêu. Nếu bạn có thêm gói hay tài khoản khác của chính mình, Claude làm tiếp bằng gói đó, [ngay trong chat đang dở](user-guide.md#hạn-mức-và-tài-khoản-claude).

![1: vòng tròn dưới ô nhập mở ra danh sách hạn mức của gói Team, đã dùng 37% và 28%, và nút Switch ở gói Pro. 2: gói Team đã hết hạn mức 5 giờ, một thẻ hỏi có tiếp tục bằng gói Pro không. 3: chat đã chuyển sang gói Pro, và Claude đang làm việc thứ ba trong năm việc.](../images/usage.png)

Vài câu để thử:

- *Vùng nào không đạt ngân sách, vì sao?*
- *Tìm và sửa lỗi công thức trong sheet này*
- *Lập bảng so sánh thực tế với ngân sách từ hai sheet này, kèm biểu đồ*
- *So ngân sách ở đây với file Budget 2026.xlsx* (khi file đó cũng đang mở)
- *Soát giúp file này trước khi tôi gửi đi*
- *So với bản tuần trước thì có gì thay đổi?* (khi cả hai bản nằm trong một file, hoặc cùng đang mở)
- *Giá bán bao nhiêu thì biên lợi nhuận đạt 25%?*
- *Đưa biểu đồ này vào một slide, ghi lý do bên cạnh*
- *Lấy doanh thu tháng trước theo vùng từ Databricks và đưa vào sheet mới*
- *Thiết lập các ô này thành auto range, để tháng nào tôi cũng cập nhật được*
- *Chuyển script Python này sang auto ranges* (kèm file script)

## Bạn cần có gì

- **Excel cho Windows**, cài trên máy tính (Windows 10 hoặc 11). Không dùng được trên Excel web và máy Mac.
- **Tài khoản Claude gói trả phí**, như Pro, Max hoặc Team, hoặc tài khoản Anthropic Console. Gói miễn phí không có Claude Code, phần mềm mà trợ lý cần để chạy.
- **Databricks**, chỉ khi bạn muốn lấy dữ liệu từ đó. Không có thì các phần khác vẫn dùng bình thường.

## Cài đặt

Hai bước, khoảng 10 phút. [Hướng dẫn có hình](install.md) chỉ rõ từng cú bấm.

1. **Giải nén.** [Tải file ZIP](../../../../releases/latest/download/Claude-x-Databricks.zip). Bấm chuột phải vào file, chọn **Properties**, đánh dấu **Unblock**, bấm **OK**. Bấm chuột phải lần nữa, chọn **Extract All...** và chọn một thư mục để lâu dài.
2. **Cài.** Mở thư mục mới và bấm đúp vào **Install**. Cài xong, nút **Claude x Databricks** đã có trên thẻ Home của Excel.

## Hai cách kết nối Databricks

| | Sign in with SSO<br>(đăng nhập SSO) | Connect directly<br>(kết nối trực tiếp) |
|---|---|---|
| **Bạn làm gì** | Trình duyệt mở ra, bạn đăng nhập bằng tài khoản công ty như khi vào trang Databricks | Bạn dán một access token, tức là chìa khóa do bạn tạo trong Databricks |
| **Chọn khi nào** | Khi dùng được. Đây là cách dễ và an toàn nhất | Khi không dùng được SSO, hoặc IT đã đưa token cho bạn |
| **Dùng được bao lâu** | Tự gia hạn. Lâu không dùng thì đăng nhập lại | Đến khi token hết hạn. Khi đó bạn tạo token mới |

<img src="../images/two-ways.png" width="406" alt="Lựa chọn giữa Sign in with SSO và Connect directly">

Bạn chọn ngay ở màn hình đầu tiên, và đổi lúc nào cũng được. [Cách kết nối, có hình](connect-databricks.md)

## Dữ liệu của tôi có an toàn không?

![Databricks gửi dữ liệu thẳng vào Excel trên máy bạn. Claude nhận câu hỏi và những ô cần để trả lời, rồi gửi câu trả lời về.](../images/data-flow.vi.png)

- **Tải dữ liệu vào bảng hay range không đi qua Claude.** Dữ liệu đi thẳng từ Databricks vào Excel. Claude chỉ thấy khi bạn hỏi về nó.
- **Claude thấy những gì cần để trả lời:** câu hỏi của bạn, các ô nó đọc để trả lời, kể cả trong các file khác có mở khung chat này, và vài dòng xem thử của câu truy vấn. Chỉ dùng với dữ liệu mà bạn được phép đưa vào tài khoản Claude của mình. Không chắc thì hỏi IT.
- **Với Databricks, add-in chỉ đọc.** Add-in không thể sửa hay xóa gì ở đó, và chỉ thấy những gì tài khoản của bạn được xem.
- **Chúng tôi không nhận gì cả.** Add-in không có máy chủ riêng và không theo dõi bạn.

Xem thêm: [dữ liệu nào đi đâu](../SECURITY.md#what-goes-where) (tiếng Anh).

## Nên biết

- Claude có thể sai. Hãy kiểm tra các số quan trọng trước khi gửi đi.
- Add-in không chạy macro, và không mở, lưu hay đóng file. Bạn tự lưu bằng Ctrl+S.
- Claude Code có hạn mức sử dụng, tùy theo gói của bạn. Khung chat cho biết [đã dùng bao nhiêu](user-guide.md#hạn-mức-và-tài-khoản-claude).

## Trợ giúp

- [Hỏi đáp và xử lý lỗi](faq.md) có câu trả lời cho phần lớn trường hợp.
- Chuyện khác? [Mở một issue](../../../../issues). Đừng gửi dữ liệu công ty, token hay mật khẩu, kể cả trong ảnh chụp màn hình.

**Xem thêm (tiếng Anh):** [Dành cho IT](../en/for-it.md) · [Có gì mới](../CHANGELOG.md) · [Dành cho lập trình viên](../CONTRIBUTING.md) · [Bảo mật](../SECURITY.md)

## Giấy phép

[MIT](../../LICENSE). Add-in có dùng [phần mềm của người khác](../THIRD-PARTY-NOTICES.md), mỗi phần theo giấy phép riêng.

Claude x Databricks là dự án độc lập. Anthropic, Microsoft và Databricks không tạo ra, không kiểm duyệt và không hỗ trợ add-in này. Claude, Excel và Databricks là nhãn hiệu của chủ sở hữu tương ứng, và logo Excel, Databricks mà biểu tượng của add-in vẽ theo cũng vậy.
