# Hướng dẫn sử dụng

[Trang chủ](README.md) · [Cài đặt](install.md) · [Kết nối Databricks](connect-databricks.md) · **Hướng dẫn sử dụng** · [Hỏi đáp và xử lý lỗi](faq.md) · [English](../en/user-guide.md)

- [Hỏi hoặc giao việc](#hỏi-hoặc-giao-việc)
- [Bạn luôn là người quyết định](#bạn-luôn-là-người-quyết-định)
- [Hỏi về một vùng ô](#hỏi-về-một-vùng-ô)
- [Dùng số từ một file khác đang mở](#dùng-số-từ-một-file-khác-đang-mở)
- [Kiểm tra, so sánh và làm sạch](#kiểm-tra-so-sánh-và-làm-sạch)
- [Làm slide trong PowerPoint](#làm-slide-trong-powerpoint)
- [Auto tables: báo cáo tự cập nhật](#auto-tables-báo-cáo-tự-cập-nhật)
- [Auto ranges: báo cáo theo mẫu riêng của bạn](#auto-ranges-báo-cáo-theo-mẫu-riêng-của-bạn)
- [Skill](#skill)
- [Tùy chỉnh (Settings)](#tùy-chỉnh-settings)
- [Phím tắt](#phím-tắt)

## Hỏi hoặc giao việc

Bấm **Claude x Databricks** trên thẻ Home, gõ điều bạn muốn rồi nhấn **Enter**. Cứ viết như đang nhắn cho đồng nghiệp, bằng tiếng Việt. Mũi tên nhỏ trên nút này đi thẳng tới **Auto tables** hoặc **Settings**.

Claude biết file nào đang mở và bạn đang chọn ô nào. Vì vậy chỉ cần nói *bảng này* hay *cột này*. Trong câu trả lời có thể có địa chỉ ô như `Sheet1!B5`. Bấm vào đó, Excel sẽ đi tới ô ấy. Câu query hay đoạn code có biểu tượng ở góc để sao chép.

| Bạn muốn | Ví dụ câu hỏi |
|---|---|
| Hiểu một file | *Giải thích sheet này đang tính gì* |
| Tìm lỗi | *Tìm và sửa lỗi công thức trong file này* |
| Lập bảng | *Lập bảng so sánh thực tế với ngân sách tháng 11 từ hai sheet này* |
| Vẽ biểu đồ | *Vẽ biểu đồ doanh thu thuần theo vùng, đặt cạnh bảng này* |
| Làm đẹp | *Định dạng bảng này giống sheet Summary* |
| Làm nổi bật | *Tô đỏ mọi số thấp hơn ngân sách, kể cả khi số thay đổi* |
| Tổng hợp | *Tạo pivot table doanh thu thuần theo cửa hàng và tháng* |
| Tìm con số cần có | *Giá bán bao nhiêu thì biên lợi nhuận đạt 25%?* |
| Thử giả định khác | *Nếu giá bán tăng 5% và giá vốn tăng 3% thì biên lợi nhuận là bao nhiêu?* |
| Soát trước khi gửi | *Soát giúp file này trước khi tôi gửi đi* |
| Nhập liệu cho đúng | *Tạo danh sách thả xuống các cửa hàng ở cột B* |
| Mang một sheet sang | *Chép sheet Costs từ file Budget 2026.xlsx sang file này* |
| Dọn dẹp | *Xóa các sheet không công thức nào dùng tới, và cố định dòng tiêu đề* |
| Lấy dữ liệu từ Databricks | *Bảng nào chứa doanh thu? Đưa doanh thu thuần tháng trước theo vùng vào sheet mới* |

**Mẹo để có câu trả lời tốt**

- Nói rõ ý nghĩa của con số: *doanh thu thuần, đã trừ hàng trả lại, chưa gồm VAT*.
- Nói rõ kỳ và đơn vị: *tháng 11/2026, đơn vị triệu đồng*.
- Chưa đúng ý? Nói chỗ cần khác đi. Bạn không phải làm lại từ đầu.
- Mỗi chủ đề mới, hãy mở một chat mới (**+**). Các chat cũ nằm ở biểu tượng đồng hồ.

### Gửi kèm ảnh hoặc file

Nhấn **Ctrl+V** trong ô nhập để thêm ảnh, ví dụ ảnh chụp màn hình. Bạn cũng có thể kéo file thả vào khung chat, hoặc bấm biểu tượng kẹp giấy. Claude xem được ảnh ngay, còn các file khác như PDF, Excel, Word hay CSV thì mở ra đọc khi cần.

- *Lập bảng này trong một sheet mới* (kèm ảnh chụp cái bảng)
- *Đặt logo này ở đầu sheet Summary*
- *So sánh bảng giá này với cột C*

Mỗi tin nhắn gửi kèm được 10 file, mỗi file tối đa 30 MB.

<img src="../images/file-names.png" width="406" alt="Một tin nhắn so sánh hai file: mỗi file là một biểu tượng và tên nằm trong câu. Trong ô nhập bên dưới có một file Excel và một file PDF.">

Muốn dùng một file mà không cần gửi kèm bản sao? Chọn file trong File Explorer, nhấn **Ctrl+Shift+C**, rồi nhấn **Ctrl+V** trong ô nhập. Bạn thấy biểu tượng và tên file nằm ngay trong câu, còn Claude mở đúng file gốc. Một câu có thể có nhiều file, ví dụ để so sánh. Rê chuột vào tên để xem file nằm ở đâu. Nếu đường dẫn vẫn giữ nguyên thì ở chỗ đó không có file nào.

### Trong lúc Claude làm việc

<img src="../images/tasks.png" width="406" alt="Danh sách bốn việc nằm trên ô nhập: một việc đã xong, một việc đang làm. Bên dưới có một tin nhắn đang chờ Claude làm xong bước này.">

- **Bạn thấy đã làm đến đâu.** Với yêu cầu nhiều bước, một danh sách phía trên ô nhập cho biết việc nào đã xong, việc nào tiếp theo. Bấm vào để thu gọn. Khi xong hết, danh sách chuyển vào chat.
- **Bạn vẫn nhắn tiếp được.** Quên điều gì? Gõ rồi nhấn **Enter**. Tin nhắn nằm chờ, và Claude đọc nó sau bước đang làm. Trong lúc chờ, bạn sửa được bằng biểu tượng bút chì hoặc bỏ đi bằng dấu **×**. Riêng skill thì bắt đầu sau khi trả lời xong.
- **Bạn cứ làm việc khác.** Khi bạn đang ở một cửa sổ khác, Windows báo cho bạn lúc một việc dài đã xong hoặc Claude cần bạn trả lời. Bấm vào thông báo để quay lại Excel. Có thể tắt trong **Settings**.

### Việc dài chạy ngầm

<img src="../images/background.png" width="406" alt="Một dòng phía trên ô nhập: Reading the sales files, 4:12, dòng mới nhất là Store 12 of 31 read, 5 giây trước, và chữ Stop. Bên dưới là danh sách việc.">

Đoạn lệnh cần vài phút sẽ chạy ngầm. Một dòng phía trên ô nhập cho biết nó đang làm gì, đã bao lâu, và dòng mới nhất nó ghi ra. Khi nó xong, Claude tự làm tiếp.

- **Bạn vẫn hỏi tiếp được.** Claude trả lời, còn đoạn lệnh vẫn chạy. Hãy để Excel và khung chat mở: đóng khung chat là nó dừng.
- **3 phút không có gì mới?** Dòng này sẽ nói rõ. Bấm **Ask Claude to check** để Claude kiểm tra. Đoạn lệnh không ghi gì ra giữa chừng cũng có thể im lặng lâu, dù vẫn đang chạy.
- **Stop** ở dòng này chỉ dừng đoạn lệnh. Nút dừng trong ô nhập chỉ dừng câu trả lời.

## Bạn luôn là người quyết định

<img src="../images/approve.png" width="406" alt="Câu hỏi Overwrite 9 cells with data, có số cũ, số mới và các nút Overwrite, No, Yes to all for this request.">

- **Trước khi ghi đè ô có dữ liệu**, bạn xem được số cũ và số mới. Bấm **Overwrite** (ghi đè) hoặc **No** (không). Ô trống thì được điền luôn, không hỏi.
- **Trước khi có gì mất hẳn**, ví dụ khi xóa một sheet, bạn luôn được hỏi. Bạn thấy trong đó có gì và công thức nào đang dùng tới nó.
- **Hoàn tác:** mỗi thay đổi là một dòng trong chat, có chữ **Undo**. Với thay đổi do Claude làm, hãy dùng chữ này, đừng dùng Ctrl+Z.
- **Dừng:** khi Claude đang làm, nút gửi trở thành nút dừng. Phím **Esc** cũng vậy.
- **Lệnh và file:** có việc cần chạy một đoạn lệnh hay lưu một file. Bạn xem trước nó là gì, rồi quyết định.

### Bớt câu hỏi

<img src="../images/edits.png" width="406" alt="Danh sách dưới ô nhập có Ask before edits, Accept all edits và Plan first. Bên cạnh là mô hình và mức effort.">

Bạn tin tưởng việc này, hoặc chỉ muốn xem kết quả sau cùng? Chọn **Accept all edits** (chấp nhận mọi thay đổi) dưới ô nhập. Khi đó Claude sửa file mà không hỏi, và mỗi thay đổi vẫn có chữ **Undo**. Chỉ những gì Undo không lấy lại được mới hỏi bạn. Chọn **Ask before edits** (hỏi trước khi sửa) để được hỏi lại như cũ.

> [!TIP]
> Undo dùng được cho thay đổi tới 500.000 ô. Trước một thay đổi thật lớn, hãy lưu file.

### Xem kế hoạch trước

<img src="../images/plan.png" width="406" alt="Kế hoạch gồm bốn bước, những gì sẽ bị ghi đè, và các nút Start, No. Bên dưới là Start, but ask before each edit.">

Với việc lớn, hãy chọn **Plan first** (lên kế hoạch trước) dưới ô nhập. Khi đó Claude chỉ xem file và dữ liệu của bạn, rồi cho biết nó định làm gì: từng bước, ghi vào đâu, và điều gì bạn cần biết trước. Chưa có gì thay đổi cho đến khi bạn quyết định:

- **Start** (bắt đầu): Claude làm đúng theo kế hoạch, không hỏi ở từng thay đổi. Thay đổi nào cũng có **Undo**, và những gì Undo không lấy lại được thì vẫn hỏi.
- **Start, but ask before each edit** (bắt đầu, nhưng hỏi trước mỗi thay đổi): lần nào bạn cũng thấy số cũ và số mới.
- **Muốn khác đi?** Gõ vào ô nhập. Bạn nhận được kế hoạch mới.
- **No** (không): không làm gì cả.

## Hỏi về một vùng ô

Muốn hỏi về đúng những ô nào đó? Hỏi ngay tại chỗ.

![1: chọn các ô. 2: một ô nhỏ mở ra ngay bên dưới để bạn gõ yêu cầu. 3: khung chat hiện từng vùng kèm yêu cầu riêng của nó.](../images/quote.png)

1. Chọn các ô. Bấm chuột phải, chọn **Quote to Claude x Databricks**, hoặc nhấn **Ctrl+Alt+Q**.
2. Gõ yêu cầu vào hộp nhỏ hiện ra cạnh các ô, rồi nhấn **Enter**. Vùng ô vào ô nhập, yêu cầu nằm ngay bên dưới.
3. Làm tương tự với các vùng khác nếu cần, kể cả ở sheet khác. Vùng nào đi liền với yêu cầu của vùng đó, nên Claude không nhầm.
4. Gửi tin nhắn. Những gì bạn gõ trong chính ô nhập là dành cho tất cả các vùng.

**Chỉ có một vùng?** Nhấn **Ctrl+Enter** trong hộp nhỏ, hoặc bấm **Send now** (gửi luôn). Yêu cầu được gửi ngay.

Bạn có thể để trống hộp nhỏ: khi đó chỉ có vùng ô được thêm vào. **Esc** đóng hộp mà không thêm gì. Trong ô nhập, bạn vẫn sửa được từng yêu cầu, hoặc bỏ một vùng bằng dấu **×**.

## Dùng số từ một file khác đang mở

Ngân sách nằm ở một file, báo cáo ở file khác? Claude đọc được cả hai, trong lúc bạn vẫn ở báo cáo của mình.

![Hai file đang mở. Trong Sales report.xlsx, Claude so ngân sách với file Budget 2026.xlsx và tìm ra một số khác nhau. Nút hình mắt xích trong ô nhập cho biết Claude đọc được một file khác.](../images/other-files.png)

1. Mở thêm file kia trong Excel, và bấm **Claude x Databricks** trong file đó một lần. File nào cũng phải mở khung chat.
2. Quay lại báo cáo. Trong ô nhập có thêm nút hình mắt xích, kèm số file khác mà Claude đọc được.
3. Hỏi điều bạn cần, nhớ nêu tên file:
   - *So ngân sách ở đây với file Budget 2026.xlsx*
   - *Lấy số nhân viên từng cửa hàng ở file nhân sự và đưa vào cột F*
   - *Cửa hàng nào có trong file tháng trước mà không có ở đây?*

**File kia có bị thay đổi không?** Không. Claude chỉ đọc. Mọi thay đổi đều nằm trong file mà bạn đang hỏi, vẫn hỏi trước và vẫn có **Undo** như thường lệ. Muốn sửa file kia? Hãy hỏi trong khung chat của chính file đó.

**Ô được chép sang là giá trị.** Chúng không đổi theo khi file kia đổi. Nếu muốn chúng đổi theo, hãy nhờ Claude dùng công thức liên kết. Khi đó Excel sẽ cảnh báo về liên kết lúc bạn mở báo cáo, và liên kết bị hỏng nếu file kia bị chuyển chỗ hoặc đổi tên. Mỗi lần chép được tối đa 50.000 ô.

### Chép nguyên cả sheet

*Chép sheet Costs và Rates từ file Budget 2026.xlsx sang file này.* Chính Excel làm việc chép, nên chỉ mất vài giây, và giữ nguyên công thức, định dạng, bảng và biểu đồ. File kia không bị thay đổi.

- **Không cần mở file kia.** Hãy thả file vào khung chat, hoặc cho Claude biết file nằm ở đâu. Với file mà Claude chưa được phép đọc, Claude sẽ hỏi bạn trước.
- **Các sheet liên quan với nhau:** hãy nêu tên trong cùng một yêu cầu. Khi đó công thức của chúng vẫn trỏ đúng sang nhau ở file này.
- **Công thức đọc một sheet mà bạn không chép sang** vẫn đọc từ file kia, pivot table cũng vậy. Claude sẽ cho bạn biết đó là những chỗ nào.
- **File này đã có tên hoặc bảng trùng tên?** Tên mới sẽ có thêm số phía sau, ví dụ `Rates_2`, để không con số nào bị sai.
- **Undo** bỏ các sheet vừa chép.

### Chọn file mà Claude được đọc

- **Không cho đọc một file:** bấm nút hình mắt xích và bỏ dấu ở file đó. Từ các file khác, Claude sẽ không đọc file này cho đến khi bạn đánh dấu lại. Chỉ đóng khung chat trong file đó là chưa đủ.
- **Không cho đọc file nào khác:** tắt **Let Claude read my other open workbooks** (cho Claude đọc các file khác đang mở) trong **Settings**.

## Kiểm tra, so sánh và làm sạch

Chính Excel làm việc tính toán, nên kết quả chính xác và nhanh, kể cả với 100.000 dòng.

| Bạn muốn | Ví dụ câu hỏi |
|---|---|
| Biết một con số từ đâu ra | *Số ở `Summary!D20` lấy từ đâu, và vì sao thấp vậy?* |
| Biết ô nào phụ thuộc vào một ô | *Nếu tôi đổi tỷ lệ này thì những số nào đổi theo?* |
| Soát file trước khi gửi | *Soát giúp file này trước khi tôi gửi đi* |
| Xem có gì thay đổi | *So sheet này với sheet tuần trước, ghép dòng theo mã cửa hàng* |
| Đối chiếu hai danh sách | *Hóa đơn nào có trong danh sách của mình mà không có bên họ?* |
| Xem nhiều giả định cùng lúc | *Lập bảng biên lợi nhuận với giá bán từ 100 đến 130 và giá vốn 60, 70, 80* |
| Giữ lại giả định để dùng sau | *Lưu các số này thành kịch bản Budget, và tạo thêm một kịch bản giá bán thấp hơn 5%* |
| Pivot table nói được nhiều hơn | *Doanh thu theo tháng, kèm tăng trưởng so với tháng trước và tỷ trọng từng vùng* |
| Làm sạch dữ liệu xuất ra | *Cột C và D là số đang ở dạng chữ, ngày cũng ở dạng chữ. Sửa giúp tôi* |

- **Soát file** tìm ô báo lỗi, số gõ đè lên công thức, công thức khác với các ô bên cạnh, tổng bỏ sót dòng, số ở dạng chữ và liên kết tới file khác. Claude cũng cho biết người nhận sẽ thấy gì: sheet và cột đang ẩn, ghi chú, bộ lọc. Chưa có gì thay đổi cho đến khi bạn yêu cầu.
- **So sánh** tự ghép đúng dòng dù thứ tự khác nhau, kể cả [với một file khác đang mở](#dùng-số-từ-một-file-khác-đang-mở). Bạn biết được chỗ nào khác, dòng nào chỉ có ở một bên, và tổng của cả hai. Cần danh sách đầy đủ, Claude đưa vào một sheet mới.
- **Bảng giả định và kịch bản** là tính năng có sẵn của Excel, ở **Data > What-If Analysis**. Vì vậy đồng nghiệp không cài add-in vẫn dùng được.
- **Làm sạch** cho bạn xem vài ví dụ trước, và một lần **Undo** là trả lại tất cả. Khi `01/02/2026` có thể là tháng 1 hoặc tháng 2, Claude sẽ hỏi bạn.

## Làm slide trong PowerPoint

Phân tích xong và cần đưa vào bài trình bày? Cứ nhờ ngay trong chat.

![Trong chat, Claude đã thêm slide 4 vào Board pack.pptx. PowerPoint hiện slide đó: tiêu đề nói South không đạt ngân sách, kèm biểu đồ lấy từ Excel và ba lý do ngắn.](../images/powerpoint.png)

1. Mở bài trình bày trong PowerPoint. Nếu chưa có, Claude tạo một bài mới.
2. Nói bạn cần slide gì:
   - *Đưa biểu đồ này vào một slide của Board pack, ghi lý do bên cạnh*
   - *Làm ba slide từ sheet này: kết quả, nguyên nhân, việc cần làm tiếp*
3. Xem lại các slide, rồi tự lưu bài trình bày.

- **Slide có sẵn vẫn giữ nguyên.** Slide mới nằm ở cuối, theo đúng mẫu của bài đó. **Undo** trong chat sẽ bỏ chúng đi.
- **Biểu đồ vẫn là biểu đồ.** Bạn chỉnh được trong PowerPoint, và nó liên kết với file Excel: chọn **Chart Design > Refresh Data** để lấy số mới. Liên kết bị hỏng nếu file Excel bị chuyển chỗ hoặc đổi tên.
- **Vùng ô thành bảng**, tối đa 15 dòng và 8 cột. Lớn hơn thì thành ảnh.

## Auto tables: báo cáo tự cập nhật

Auto table là một bảng Excel có gắn câu truy vấn Databricks. Bạn thiết lập một lần. Từ đó về sau chỉ cần chọn kỳ, bấm **Run**, và số mới được tải vào.

Để dùng phần này, bạn cần [kết nối Databricks](connect-databricks.md).

### Thiết lập

Cách dễ nhất là nói trong chat: *Đưa doanh thu thuần theo vùng và theo tháng từ Databricks vào sheet mới. Tháng nào tôi cũng muốn cập nhật.* Claude tìm bảng, viết câu truy vấn và tạo auto table cho bạn.

Bạn đã có sẵn bảng và câu truy vấn?

![1: chọn bảng Excel, đặt tên và dán câu truy vấn. 2: chọn cột nào vào cột nào, và cách xử lý khi chạy lại.](../images/auto-form.png)

1. Trong thẻ **Auto tables**, bấm **Add table**. Chọn bảng Excel, đặt tên và dán câu truy vấn.
   - Chưa có bảng Excel? Chọn vùng dữ liệu và nhấn **Ctrl+T** trước.
   - Chưa có câu truy vấn? Bấm **Ask Claude to write it** để nhờ Claude viết.
   - Trong câu truy vấn có ngày cố định? Add-in sẽ đề nghị thay bằng kỳ dữ liệu (**data period**), để bạn không phải sửa ngày nữa.
2. Bấm **Check query** để kiểm tra. Chọn cột nào của câu truy vấn vào cột nào của bảng. Các cột công thức được giữ nguyên và tự chép xuống dòng mới.
3. Chọn cách xử lý khi chạy lại (**When it runs again**):

   | Lựa chọn | Add-in làm gì | Hợp với |
   |---|---|---|
   | **Replace the same period**<br>Thay đúng kỳ đó | Thay các dòng có cùng giá trị ở cột khóa (**Key column**), ví dụ cùng một tháng. Các dòng khác vẫn còn | Báo cáo dài thêm mỗi tháng. Chạy hai lần cũng không sao |
   | **Replace everything**<br>Thay tất cả | Bỏ hết dòng cũ, chỉ còn dòng mới | Danh sách tại thời điểm hôm nay |
   | **Add new rows only**<br>Chỉ thêm dòng mới | Thêm dòng mới vào dưới các dòng cũ | Nhật ký. Chạy hai lần thì dòng bị trùng |

   Ngày ở cột khóa phải luôn ghi theo cùng một cách: 31/10 và 01/10 là hai giá trị khác nhau, dù đều là tháng 10. Add-in sẽ báo khi còn dòng cũ của kỳ đó ở lại vì lý do này.

4. Bấm **Save and run**, rồi lưu file bằng **Ctrl+S**. Thiết lập nằm ngay trong file Excel.

### Mỗi tháng

<img src="../images/auto-tables.png" width="406" alt="Thẻ Auto tables với kỳ dữ liệu Last month và nút Run all 3 tables.">

1. Mở thẻ **Auto tables** và chọn kỳ dữ liệu (**Data period**), ví dụ **Last month** (tháng trước). Kỳ này áp dụng cho mọi bảng trong file.
2. Bấm **Run all tables** để chạy tất cả, hoặc **Run** ở từng bảng.
3. Kiểm tra số liệu và lưu file.

Bạn có thể dừng bất cứ lúc nào. Khi đó mỗi bảng hoặc đã mới hoàn toàn, hoặc vẫn y như cũ.

### Cả nhóm dùng chung một file

Câu truy vấn và thiết lập của auto table được lưu trong file Excel, không phải trên máy của bạn. Vì vậy đồng nghiệp mở cùng file đó, ví dụ trên SharePoint, là thấy ngay và cũng chạy được. Mỗi người cần có add-in này và [kết nối Databricks](connect-databricks.md) của riêng mình, với quyền xem dữ liệu. Việc này không cần gói Claude.

- Dưới mỗi bảng có ghi ai chạy lần cuối và lúc nào. Dữ liệu mới nằm trong file, nên chỉ cần một người chạy. Nếu bật AutoSave, những người khác thấy ngay. Nếu không, hãy lưu file.
- Kỳ dữ liệu (**Data period**) dùng chung cho tất cả những ai đang mở file.
- Đồng nghiệp đổi câu truy vấn hoặc kỳ dữ liệu? Add-in hiện thay đổi đó khi bạn bấm vào một ô trong file, và không chạy trước khi bạn thấy nó.
- Đừng chạy cùng một bảng vào cùng một lúc.

### Thêm

- **Ask about it**: nhờ Claude giải thích số liệu lấy từ đâu.
- **Ask Claude to fix it**: hiện ra khi câu truy vấn có lỗi, để nhờ Claude sửa.
- **Unlink**: gỡ câu truy vấn. Dữ liệu vẫn ở lại trong bảng.

Báo cáo của bạn không phải bảng Excel, và bạn cũng không muốn đổi? Hãy dùng [auto range](#auto-ranges-báo-cáo-theo-mẫu-riêng-của-bạn).

## Auto ranges: báo cáo theo mẫu riêng của bạn

Không phải báo cáo nào cũng là bảng Excel. Nhiều báo cáo là các ô bình thường do người làm tự trình bày: mỗi tháng một cột, mỗi tên một dòng, xen kẽ các dòng cộng. Auto range điền số từ Databricks vào đúng những ô đó và không đụng tới phần còn lại. Không ai phải chạy script: câu truy vấn và vị trí điền số được lưu trong file, giống như [auto table](#auto-tables-báo-cáo-tự-cập-nhật).

Có hai loại:

| Loại | Trông như thế nào | Khi chạy |
|---|---|---|
| **Month table**<br>Bảng theo tháng | Mỗi tháng một cột, mỗi tên một dòng | Điền tháng bạn chọn. Các tháng khác, công thức và tổng vẫn còn nguyên |
| **List**<br>Danh sách | Các dòng nằm dưới một dòng tiêu đề | Dòng cũ nhường chỗ cho dòng mới. Danh sách dài ngắn theo dữ liệu |

### Nhờ Claude thiết lập

![1: báo cáo được đính kèm vào câu hỏi cho Claude. 2: một thẻ cho biết ô nào sẽ được điền, và so sánh một tháng đã có trong sheet với Databricks.](../images/range-setup.png)

1. Chọn các ô của báo cáo, từ dòng ghi tháng tới dòng cuối cùng. Trong thẻ **Auto ranges**, bấm **Set up with Claude**, hoặc **Add range** nếu đã có sẵn một range.
2. Nói rõ đó là số gì, đơn vị nào, rồi gửi. Claude viết câu truy vấn.
3. Trước khi lưu, một thẻ sẽ so sánh một tháng đã có trong sheet với kết quả từ Databricks. Có chênh lệch? Bấm **No** và hỏi Claude vì sao.
4. Bấm **Save**, rồi lưu file bằng **Ctrl+S**.

Sau này muốn thay đổi? Nhờ Claude, hoặc bấm **Edit**.

### Chạy

<img src="../images/auto-ranges.png" width="406" alt="Thẻ Auto ranges sau khi chạy: một dòng cho biết đã thêm tháng mới và điền 6 ô, có chữ Undo.">

Chọn kỳ dữ liệu (**Data period**) và bấm **Run**. Nút **Run all** cập nhật cả auto table lẫn auto range trong file, dù bạn đang ở thẻ nào. Tất cả dùng chung một kỳ. Phần [cả nhóm dùng chung một file](#cả-nhóm-dùng-chung-một-file) cũng đúng với auto range.

### Khi sang tháng mới

![Một thẻ hỏi có thêm cột cho 2026-11 trước cột Total không. Thẻ cho thấy công thức nào được chép và tổng nào sẽ gồm cả tháng mới.](../images/range-month.png)

Chưa có cột cho tháng đó? Add-in đề nghị thêm một cột, với định dạng và công thức giống tháng trước. Các ô tổng đang cộng tất cả các tháng sẽ cộng thêm tháng mới. Bạn xem trước các công thức, và add-in luôn hỏi việc này, kể cả khi đang chọn **Accept all edits**.

Add-in không biết được biểu đồ lấy dữ liệu tới cột nào. Khi biểu đồ có thể vẫn dừng ở tháng cũ, add-in sẽ báo, và nút **Ask Claude to add** kèm tên tháng mới sẽ nhờ Claude sửa.

Báo cáo luôn chỉ có 12 tháng gần nhất? Hãy nói với Claude: khi đó các tiêu đề tháng dịch chuyển, và không có cột nào được thêm.

### Khi add-in dừng lại

Nếu không chắc số phải vào ô nào, add-in không ghi gì vào range đó. Các bảng và range khác vẫn chạy tiếp.

- **Một tên chưa có dòng**, ví dụ một kênh bán mới. Thiếu dòng thì tổng sẽ bị thấp. Bấm **Ask Claude to add the row** để nhờ Claude thêm dòng.
- **Tiêu đề cột đã đổi tên.** Bấm **It is the same column** nếu chỉ đổi tên, vẫn là cột đó.
- **Một tên xuất hiện nhiều lần.** Các dòng trùng tên cần có nhóm ở phía trên hoặc bên cạnh, ví dụ *Furniture, Stores* và *Lighting, Stores*.

### Bạn đang dùng script Python

[Gửi kèm script](#gửi-kèm-ảnh-hoặc-file) trong chat và nhờ Claude chuyển sang auto ranges. Claude đọc xem script chạy câu truy vấn nào, tính gì và ghi vào đâu, chuyển phần tính toán vào câu truy vấn, rồi so sánh với một tháng mà script đã điền. Hãy xem các chênh lệch trước khi lưu, và giữ script lại cho tới khi chạy ổn một tháng.

- Auto range chạy khi bạn bấm **Run**, lúc Excel đang mở. Báo cáo nào phải có sẵn mỗi sáng mà không cần bạn thì vẫn dùng script.
- Gửi mail, tạo bản sao file và các việc khác ngoài con số vẫn nằm ở script.
- Đừng để script lưu cùng file này bằng *openpyxl*: việc đó xóa thiết lập của mọi auto table và auto range.

## Skill

Skill là bộ hướng dẫn cho một việc lặp đi lặp lại, ví dụ cách nhóm bạn lập báo cáo tháng. Skill trên máy và skill trong tài khoản Claude của bạn đều dùng được ở đây. Gõ **/** hoặc bấm nút **/**, rồi chọn một skill. Đang gõ giữa câu cũng gọi được, và một tin nhắn có thể gọi nhiều skill.

<img src="../images/skills.png" width="406" alt="Danh sách skill hiện ra sau khi gõ dấu gạch chéo.">

Muốn tự tạo skill? [Skill là gì](https://support.claude.com/en/articles/12512176-what-are-skills) (tiếng Anh)

## Hạn mức và tài khoản Claude

Gói Claude nào cũng có một hạn mức cho 5 giờ và một hạn mức cho cả tuần. Vòng tròn nhỏ dưới ô nhập cho biết hạn mức đầy nhất đã dùng bao nhiêu: màu xám, từ 80% thành màu vàng nâu, và màu đỏ khi đã hết. Bấm vào để xem từng hạn mức và khi nào được tính lại.

<img src="../images/usage.png" width="1118" alt="1: vòng tròn mở ra danh sách hạn mức của gói Team và nút Switch ở gói Pro. 2: một thẻ báo gói Team đã hết hạn mức 5 giờ, và hỏi có tiếp tục bằng gói Pro không. 3: chat đã chuyển sang gói Pro, và Claude đang làm việc thứ ba trong năm việc.">

**Hết hạn mức giữa chừng?** Những gì đã có trong file vẫn còn nguyên. Bạn có thể chờ đến khi hạn mức được tính lại, hoặc bấm **Continue with …** (tiếp tục bằng …) nếu bạn có thêm gói hay tài khoản khác của chính mình. Claude làm tiếp từ chỗ đang dở, ngay trong chat đó.

Bạn cũng có thể đổi trước khi hết: bấm vòng tròn, rồi bấm **Switch** (chuyển). Từ lúc đó, tài khoản bạn chọn trả lời trong mọi file. Nếu Claude đang trả lời dở, nó làm xong câu đó rồi mới chuyển.

### Thêm tài khoản

1. Bấm vòng tròn, rồi bấm **Add an account** (thêm tài khoản). Nút này cũng có trong **Settings > Claude accounts**.
2. Trình duyệt mở ra. Bạn đăng nhập trên trang của Claude. Một email có hai gói, ví dụ Pro và Team? Hãy chọn gói ngay ở đó. Trang web vẫn nhớ tài khoản bạn dùng lần trước, nên muốn dùng tài khoản khác thì đăng xuất ở trang đó trước.
3. Quay lại Excel. Tài khoản đã có trong danh sách, và bạn tự quyết định khi nào chuyển.

Các chat, skill, chỉ dẫn và ghi nhớ dùng chung cho mọi tài khoản. Riêng Connectors thì không, vì chúng thuộc về từng tài khoản. Tài khoản làm tiếp một chat sẽ nhận những gì có trong chat đó, nên hãy cân nhắc dữ liệu công ty có được đưa vào gói cá nhân không.

### Đăng xuất hoặc xóa một tài khoản

Vào **Settings > Claude accounts**.

- **Sign out** (đăng xuất): tài khoản vẫn nằm trong danh sách, và bạn đăng nhập lại được ngay ở đó.
- **Remove** (xóa): tài khoản được đăng xuất và không còn trong danh sách.

Các chat vẫn còn, và tiếp tục bằng tài khoản kế tiếp đang đăng nhập. Tài khoản đầu tiên là của chính Claude Code: đăng xuất nó thì Claude Code trong terminal và trong VS Code cũng bị đăng xuất.

## Tùy chỉnh (Settings)

<img src="../images/settings.png" width="762" alt="Màn hình Settings. 1: Version và Claude accounts. 2: Databricks, Instructions, Memory, và Commands and files.">

| Mục | Dùng để làm gì |
|---|---|
| **Version** (phiên bản) | Bạn đang dùng bản nào. Bản mới [tự được cài](install.md#cập-nhật-bản-mới) |
| **Claude accounts** (tài khoản Claude) | Tài khoản nào đang trả lời, đã dùng bao nhiêu, [thêm tài khoản, đăng xuất](#hạn-mức-và-tài-khoản-claude) |
| **Databricks** | [Kết nối](connect-databricks.md) của bạn |
| **Instructions** (chỉ dẫn) | Những điều Claude luôn phải nhớ: đơn vị, định nghĩa, văn phong, ngôn ngữ |
| **Memory** (ghi nhớ) | Từng điều riêng lẻ. Bạn cũng có thể nói trong chat: *hãy nhớ năm ngân sách của chúng tôi bắt đầu từ tháng 4* |
| **Commands and files** (lệnh và file) | **Ask me every time** là lần nào cũng hỏi bạn. **Let Claude decide** là để Claude tự quyết, cho việc dài |
| **Notifications** (thông báo) | Windows có báo cho bạn khi Claude làm xong hoặc cần trả lời không, lúc bạn đang ở cửa sổ khác |
| **Other open workbooks** (các file khác đang mở) | Claude có được đọc [các file khác đang mở](#dùng-số-từ-một-file-khác-đang-mở) không |
| **Connectors** | Cho Claude dùng những gì bạn đã kết nối trong tài khoản Claude, như email hay lịch |
| **Remote Control** | Tiếp tục chat [trên điện thoại](#tiếp-tục-trên-điện-thoại) |
| **This chat** (chat này) | Cho biết chat đã dài đến đâu. Chat dài có thể được tóm tắt lại |
| **This computer** (máy tính này) | Bộ nhớ đã đầy đến đâu, và chương trình nào dùng nhiều nhất. Xem [Excel chậm hoặc bị đứng](faq.md#nút-bấm-và-khung-chat) |

Bạn chọn **mô hình** và **effort** (mức suy nghĩ) ở dưới ô nhập. **Default** và **Standard** hợp với hầu hết công việc. Mức cao hơn trả lời câu khó tốt hơn, nhưng lâu hơn và tốn nhiều hạn mức hơn. Chưa thấy mô hình mới? Hãy mở một chat mới: danh sách này lấy từ Claude Code, được cập nhật mỗi ngày một lần.

### Code mode

Với **Code mode**, Claude làm nhiều bước trong một lượt và chỉ đọc phần kết quả cần thiết. Cách này có ích khi phải xem nhiều ô hoặc nhiều sheet, vì tốn ít hạn mức hơn. Với câu hỏi ngắn, bạn sẽ không thấy khác biệt. Bạn vẫn duyệt các thay đổi, script và file như trước.

Lúc đầu Code mode được bật sẵn. Công tắc nằm ở cuối danh sách mô hình, dưới ô nhập. Chat đã bắt đầu mà không có Code mode thì sẽ giữ nguyên như vậy, nên hãy bật trước khi mở chat mới. Nếu thấy **Needs Git for Windows** (cần Git for Windows), hãy cài [Git for Windows](https://git-scm.com/downloads/win), hoặc cứ dùng tiếp: mọi thứ khác vẫn chạy bình thường. Code mode là tính năng thử nghiệm của Claude Code, nên hãy tắt nó nếu chat có gì bất thường.

### Browser

Claude có thể làm việc trên các trang web bằng chính trình duyệt của bạn: tra thông tin, chép số vào sheet hoặc điền biểu mẫu. Claude dùng được cả những trang bạn đã đăng nhập, và bạn thấy mọi thao tác trong một tab riêng.

1. Chỉ một lần: cài tiện ích [Claude in Chrome](https://chromewebstore.google.com/detail/claude/fcoeoabgfenejglbffodgkkbkcdhcgfn) trong Chrome hoặc Edge. Đăng nhập ở đó bằng đúng tài khoản và tổ chức Claude đang dùng ở đây.
2. Mở danh sách mô hình dưới ô nhập và bật **Browser**. Công tắc này chỉ áp dụng cho chat đang mở: chat mới sẽ bắt đầu mà không có trình duyệt.
3. Nói việc bạn cần. Claude hỏi trước khi dùng một trang web. **Always allow** (luôn cho phép) có hiệu lực với trang đó, trong chat này.

Hãy đọc kỹ Claude muốn làm gì trước khi cho phép một trang mà ở đó có thể gửi, thanh toán hoặc thay đổi dữ liệu. [Code mode](#code-mode) tắt khi trình duyệt đang bật, và chat này sẽ tiếp tục mà không có nó. Tính năng này cần một gói Claude, tài khoản Anthropic Console không dùng được.

### Tiếp tục trên điện thoại

Bấm **Continue on my phone**, rồi mở ứng dụng Claude và chọn **Claude x Databricks**. Cứ để Excel và khung chat mở trên máy tính, vì công việc chạy ở đó. Xong thì bấm **Bring it back here**. Chat đó sẽ tiếp tục mà không có [Code mode](#code-mode), còn chat mới thì vẫn có.

Trong ứng dụng Claude, hãy đăng nhập đúng tài khoản đang dùng ở đây. Tính năng này cần một gói Claude. Tài khoản Anthropic Console không dùng được. Với tài khoản Claude của công ty, có thể người quản lý tài khoản phải bật tính năng này trước.

## Phím tắt

| Phím | Tác dụng |
|---|---|
| **Ctrl+Alt+Q** | Hỏi về các ô đang chọn |
| **Ctrl+Enter** | Trong hộp nhỏ cạnh các ô: gửi ngay |
| **Enter** | Gửi |
| **Ctrl+V** | Thêm ảnh hoặc file bạn vừa sao chép |
| **Shift+Enter** | Xuống dòng |
| **/** | Chọn skill, ở bất kỳ chỗ nào trong tin nhắn |
| **Esc** | Dừng, hoặc đóng một màn hình trong khung chat |
