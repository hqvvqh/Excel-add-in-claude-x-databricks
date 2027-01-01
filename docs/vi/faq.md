# Hỏi đáp và xử lý lỗi

[Trang chủ](README.md) · [Cài đặt](install.md) · [Kết nối Databricks](connect-databricks.md) · [Hướng dẫn sử dụng](user-guide.md) · **Hỏi đáp và xử lý lỗi** · [English](../en/faq.md)

## Hỏi đáp

**Tốn bao nhiêu tiền?**<br>
Add-in miễn phí. Bạn cần một gói Claude trả phí, và những gì bạn hỏi được tính vào hạn mức của gói đó. Với tài khoản Anthropic Console, bạn trả theo lượng dùng. Phía Databricks, mỗi câu truy vấn tốn chi phí như khi công ty bạn chạy trực tiếp ở đó.

**Claude có thấy hết dữ liệu của tôi không?**<br>
Không. Với mỗi câu hỏi, Claude nhận tên file, địa chỉ các ô đang chọn, và tên [các file khác đang mở](user-guide.md#dùng-số-từ-một-file-khác-đang-mở) có khung chat này. Sau đó nó đọc những ô cần để trả lời. Dữ liệu mà auto table hay auto range tải về đi thẳng vào Excel. Danh sách đầy đủ ở [dữ liệu nào đi đâu](../SECURITY.md#what-goes-where) (tiếng Anh).

**Add-in có làm hỏng file của tôi không?**<br>
Add-in hỏi trước khi ghi đè ô có dữ liệu, trừ khi bạn đã chọn [Accept all edits](user-guide.md#bớt-câu-hỏi). Phần lớn thay đổi hoàn tác được ngay trong chat, còn những gì không hoàn tác được thì luôn hỏi. Nó không bao giờ tự lưu file. Vì vậy bản trên ổ đĩa vẫn như cũ cho đến khi bạn nhấn **Ctrl+S**.

**Claude làm được gì trong Excel, và không làm được gì?**<br>
Claude làm việc được với ô và công thức, sheet, dòng và cột, định dạng, tô màu theo điều kiện (conditional formatting), danh sách thả xuống (data validation), sắp xếp và lọc, bảng, pivot table và slicer, biểu đồ, ảnh và hộp chữ, ghi chú, tên vùng và cài đặt trang in. Claude còn [kiểm tra, so sánh và làm sạch](user-guide.md#kiểm-tra-so-sánh-và-làm-sạch) dữ liệu, thử các giả định khác, và [làm được slide trong PowerPoint](user-guide.md#làm-slide-trong-powerpoint). Claude không chạy hay viết macro, và không mở, lưu hay đóng file.

**Add-in có thay đổi gì trong Databricks không?**<br>
Không. Nó chỉ đọc, và chỉ đọc những gì tài khoản của bạn được xem.

**Tôi có cần biết SQL không?**<br>
Không. Claude viết câu truy vấn cho bạn. Trước khi dùng số liệu, hãy hỏi Claude bằng lời bình thường xem câu truy vấn đang tính những gì.

**Dùng được tiếng Việt không?**<br>
Được. Các nút bằng tiếng Anh, còn bạn hỏi bằng tiếng Việt và Claude trả lời bằng tiếng Việt.

**Có dùng được trên Excel web, máy Mac hay máy tính bảng không?**<br>
Không, chỉ dùng được với Excel cài trên Windows. Bạn có thể tiếp tục một chat [trên điện thoại](user-guide.md#tiếp-tục-trên-điện-thoại), trong lúc Excel vẫn mở trên máy tính.

**Đồng nghiệp không có add-in có mở được file của tôi không?**<br>
Được. Đó là file Excel bình thường. Chỉ khi muốn chạy lại auto table hay auto range mới cần add-in.

**Tôi đang dùng phiên bản nào?**<br>
Mở file `CHANGELOG.md` trong thư mục `docs` của add-in, ví dụ bằng Notepad. Số đầu tiên là phiên bản của bạn. Bản mới nhất xem ở [Có gì mới](../CHANGELOG.md) (tiếng Anh).

**Add-in này của Anthropic, Microsoft hay Databricks?**<br>
Không phải. Đây là dự án độc lập, mã nguồn mở. Databricks cũng có [add-in riêng của họ](https://docs.databricks.com/aws/en/integrations/excel).

## Cài đặt

**Windows cảnh báo về file Install**<br>
Windows làm vậy với chương trình tải từ internet mà không có chữ ký số. Làm bước **Unblock** thì không bị, xem [bước 1](install.md#1-tải-về-và-giải-nén). Chỉ làm tiếp nếu bạn tải file từ trang này.

**Cửa sổ cài đặt không mở, hoặc có thông báo rằng script không được phép chạy**<br>
Công ty bạn không cho chạy script trên máy này. Hãy nhờ IT cài giúp, và gửi cho họ trang [For IT](../en/for-it.md) (tiếng Anh).

**"The packages could not be installed"** (không cài được các gói)<br>
Bộ cài không ra được internet. Hãy kiểm tra kết nối. Trong công ty, có thể tường lửa đang chặn: IT xem các địa chỉ cần mở ở trang [For IT](../en/for-it.md#addresses-that-must-be-open).

**Bộ cài không tìm thấy hoặc không cài được Python**<br>
Cài Python 3.13 (64-bit) từ [python.org](https://www.python.org/downloads/windows/) hoặc từ kho phần mềm của công ty. Rồi bấm đúp vào **Install** lần nữa.

## Nút bấm và khung chat

**Không thấy các nút trên thẻ Home**<br>
Đóng Excel và bấm đúp vào **Install** trong thư mục của add-in lần nữa. Vẫn không có nút? Hãy xem trong danh sách của Excel:

1. Vào **File > Options > Add-ins**. Ở dưới cùng, cạnh **Excel Add-ins**, bấm **Go...**

   <img src="../images/options.png" width="692" alt="Cửa sổ Options của Excel. 1: Add-ins. 2: nút Go.">

2. Không có **Claude x Databricks** trong danh sách: bấm **Browse...** và chọn file **Claude x Databricks** trong thư mục của add-in. Với Excel 32-bit, chọn file trong `addin\x86`. Excel hỏi có chép file vào thư mục riêng của nó không? Bấm **No**.
3. Có trong danh sách nhưng chưa được đánh dấu: đánh dấu rồi bấm **OK**.

   <img src="../images/addins.png" width="424" alt="Danh sách add-in. 1: Browse. 2: Claude x Databricks đã được đánh dấu. 3: OK.">

4. Đã đánh dấu mà vẫn không có nút: bỏ dấu, bấm **OK**, mở lại danh sách và đánh dấu lại.
5. Vẫn không được? Trong **File > Options > Add-ins**, ở ô **Manage** chọn **Disabled Items** rồi bấm **Go...**. Nếu thấy add-in ở đó, hãy bật lại.

**"The file format and extension don't match", hoặc Excel không mở được add-in**<br>
Đóng Excel và bấm đúp vào **Install** lần nữa. Bộ cài sẽ gỡ chặn các file và chọn đúng file cho Excel của bạn: Excel 32-bit cần file khác với Excel 64-bit.

**Khung chat báo trợ lý chưa được cài hoặc không tìm thấy**<br>
Thư mục của add-in đã bị di chuyển hoặc xóa. Đặt lại chỗ cũ, hoặc tải lại, rồi bấm đúp vào **Install**.

**Khung chat đứng ở "Starting the assistant…"** (đang khởi động trợ lý)<br>
Sau khi bật máy, bước này có thể mất tới một phút. Nếu lâu hơn, hãy đóng khung chat, mở **Claude x Databricks** từ menu Start, rồi thử lại.

**"Microsoft Edge WebView2 is not on this computer"** (máy chưa có WebView2)<br>
Windows 11 có sẵn. Với Windows 10, cài **Evergreen Bootstrapper** từ [Microsoft](https://developer.microsoft.com/microsoft-edge/webview2), hoặc nhờ IT.

**Khung chat không phản ứng, và báo Excel đang đợi bạn**<br>
Bạn đang gõ dở trong một ô, hoặc Excel đang mở một cửa sổ. Nhấn **Enter** hoặc **Esc**, hoặc đóng cửa sổ đó. Lúc Claude đang làm slide, cửa sổ đó cũng có thể nằm bên PowerPoint.

**Excel chậm hoặc bị đứng**<br>
Thường là do bộ nhớ của máy đã đầy. Từ mức 85%, khung chat cảnh báo ngay trên ô nhập, và khi gần đầy thì cho biết chương trình nào dùng nhiều nhất. Hãy lưu file, rồi đóng những gì không cần, ví dụ các tab trong trình duyệt. **Close idle chats** (đóng các chat đang nghỉ) cũng giải phóng bộ nhớ: các chat đó mở lại khi bạn viết tiếp vào. Lúc nào bạn cũng xem được trong **Settings**, mục **This computer**.

<img src="../images/memory.png" width="406" alt="Khung đỏ phía trên ô nhập: bộ nhớ đã đầy 96%. Có danh sách các chương trình dùng nhiều nhất, và hai nút Close 2 idle chats, Hide.">

**Windows không báo cho tôi khi Claude làm xong**<br>
Windows chỉ báo khi bạn đang ở một cửa sổ khác, và với việc đã xong thì chỉ khi việc đó mất hơn 10 giây. Hãy xem trong **Settings** mục **Tell me when Claude is done or needs an answer** có đang bật không. Trong Windows, chế độ *Do not disturb* (không làm phiền) và *Focus* (tập trung) sẽ ẩn các thông báo này.

**Ctrl+Alt+Q không có tác dụng**<br>
Chương trình khác đang dùng phím này. Hãy bấm chuột phải vào các ô và chọn **Quote to Claude x Databricks**.

## Claude

**Trình duyệt mở ra, nhưng tôi vẫn chưa đăng nhập được Claude**<br>
Bấm **Cancel** trong khung chat, rồi bấm **Sign in** lần nữa. Nếu không được, khung chat sẽ cho biết lý do. Trình duyệt hiện một mã? Mở mục **The browser did not open?** trong khung chat và dán mã vào đó. Hãy dùng tài khoản có gói trả phí. Nếu công ty bạn chặn claude.ai, chỉ IT mới giúp được.

**"You have used … of your Claude limit"** (đã dùng … hạn mức Claude)<br>
Gói Claude nào cũng có hạn mức cho 5 giờ và hạn mức cho một tuần. Thông báo cho biết khi nào được tính lại. Vòng tròn dưới ô nhập cho biết [đã dùng bao nhiêu](user-guide.md#hạn-mức-và-tài-khoản-claude), và ở đó bạn chuyển được sang gói khác của mình. Những gì Claude làm trong chương trình khác cũng được tính vào. [Các gói Claude](https://claude.com/pricing) (tiếng Anh)

**Tôi thêm tài khoản, nhưng khung chat báo tài khoản đã có trong danh sách**<br>
Trình duyệt vẫn đang đăng nhập tài khoản đó. Hãy đăng xuất ở [claude.ai](https://claude.ai), rồi bấm **Add an account** lần nữa. Một email có hai gói thì bạn chọn gói ở trang xin quyền truy cập.

**Một việc dài có vẻ đứng yên**<br>
Hãy nhìn phía trên ô nhập. Ở đó có một dòng cho biết [việc gì đang chạy ngầm](user-guide.md#việc-dài-chạy-ngầm), đã bao lâu, và nó ghi ra gì gần nhất. Không có gì mới? Bấm **Ask Claude to check**. Không thấy dòng nào? Khi đó đồng hồ ở bước cuối trong chat cho biết Claude vẫn đang làm.

**Câu trả lời bị sai**<br>
Nói chỗ nào sai và bạn nghĩ phải ra sao. Nêu định nghĩa bạn dùng: *doanh thu thuần là đã trừ hàng trả lại*. Nếu lần nào cũng cần, hãy ghi vào **Settings > Instructions**.

**Claude không thấy file kia của tôi**<br>
Hãy bấm **Claude x Databricks** trong cả file đó, để khung chat mở ở đó. Rồi xem nút hình mắt xích trong ô nhập: file có trong danh sách và có được đánh dấu không? Nếu không có nút này, có thể **Let Claude read my other open workbooks** đang tắt trong **Settings**.

**Claude báo Excel đang bận ở file kia**<br>
Bạn đang gõ dở trong một ô ở file đó, Excel đang mở một cửa sổ, hoặc một auto table đang tải. Hãy làm xong việc đó trước, ví dụ nhấn **Enter** hoặc **Esc**, rồi hỏi lại.

**Chat chậm hoặc quên những gì đã nói**<br>
Mỗi chủ đề mới, hãy mở chat mới bằng dấu **+**. Chat dài mất nhiều thời gian hơn và tốn nhiều hạn mức hơn.

## Databricks, auto tables và auto ranges

**Không kết nối được**<br>
Xem [Không kết nối được](connect-databricks.md#không-kết-nối-được).

**Câu truy vấn bị lỗi**<br>
Add-in chỉ ra dòng bị lỗi và giải thích bằng lời dễ hiểu (tiếng Anh). Bấm **Ask Claude to fix it** để nhờ Claude sửa, hoặc tự sửa.

**"Your Databricks account does not have access to this data"** (tài khoản của bạn không được xem dữ liệu này)<br>
Câu truy vấn không sai, nhưng bạn chưa có quyền đọc bảng này. Hãy hỏi nhóm dữ liệu của công ty.

**Chạy lâu**<br>
Câu truy vấn đầu tiên trong ngày phải khởi động SQL warehouse, có thể mất nửa phút hoặc hơn. Các lần sau nhanh hơn. Câu truy vấn nào quá 30 phút sẽ bị dừng.

**"The query returns more than 200,000 rows"** (quá 200.000 dòng)<br>
Đó là mức tối đa cho một bảng. Hãy nhờ Claude cộng gộp ngay trong câu truy vấn, ví dụ theo ngày hoặc theo cửa hàng.

**Dòng dữ liệu bị trùng**<br>
Bảng đang để **Add new rows only** và đã chạy hai lần cho cùng một kỳ. Bấm **Undo**. Rồi bấm **Edit** và chọn **Replace the same period**.

**Auto range dừng lại và không ghi gì**<br>
Add-in gặp thứ không biết đặt vào đâu, ví dụ một tên chưa có dòng. Khung đỏ cho biết đó là gì và làm gì tiếp. Xem [Khi add-in dừng lại](user-guide.md#khi-add-in-dừng-lại).

**Biểu đồ không có tháng mới**<br>
Add-in không biết được biểu đồ lấy dữ liệu tới cột nào. Sau khi chạy, bấm **Ask Claude to add** kèm tên tháng mới, hoặc nhờ Claude trong chat.

**Các auto table hoặc auto range biến mất**<br>
Thiết lập của chúng nằm trong file Excel. Bạn đã lưu file sau khi tạo chưa? File **.csv** không chứa được: hãy dùng **.xlsx**. Thiết lập cũng mất khi có người dùng **Inspect Document** để xóa *Custom XML Data*, hoặc khi một script Python lưu file bằng *openpyxl*.

## Không có ở đây?

[Mở một issue](../../../../issues) và cho biết bạn đã làm gì, bạn mong điều gì và điều gì đã xảy ra. File `server.log` trong thư mục của add-in có thể giúp tìm lỗi. Hãy xem qua file đó trước, và bỏ dữ liệu công ty, token và mật khẩu ra.
