# Cài đặt Claude x Databricks

[Trang chủ](README.md) · **Cài đặt** · [Kết nối Databricks](connect-databricks.md) · [Hướng dẫn sử dụng](user-guide.md) · [Hỏi đáp và xử lý lỗi](faq.md) · [English](../en/install.md)

Mất khoảng 10 phút và chỉ làm một lần. Bạn không cần quyền admin.

**Trước khi bắt đầu**, hãy kiểm tra bạn đã có:

- Windows 10 hoặc 11, có cài Excel trên máy. Excel mở trong trình duyệt không dùng được add-in này.
- Tài khoản Claude gói trả phí (như Pro, Max hoặc Team), hoặc tài khoản Anthropic Console.
- Kết nối internet.

> [!NOTE]
> Nếu là máy của công ty, hãy hỏi IT trước xem bạn có được cài add-in không. Những gì IT muốn biết có ở trang [For IT](../en/for-it.md) (tiếng Anh).

## 1. Tải về và giải nén

1. [Tải file ZIP](../../../../releases/latest/download/Claude-x-Databricks.zip). Bạn dùng Git? Vậy hãy clone repo này, rồi làm tiếp từ bước 2, **Cài**.
2. Tìm file trong thư mục **Downloads**. Bấm chuột phải vào file, chọn **Properties**. Đánh dấu **Unblock** ở phía dưới, rồi bấm **OK**.<br>
   Windows chặn file tải từ internet cho đến khi bạn làm bước này. Không thấy **Unblock**? Cứ làm tiếp.

   <img src="../images/unblock.png" width="424" alt="Cửa sổ Properties của file ZIP. 1: đánh dấu Unblock. 2: bấm OK.">

3. Bấm chuột phải vào file ZIP lần nữa, chọn **Extract All...**. Chọn một thư mục để lâu dài, ví dụ thư mục người dùng của bạn: `C:\Users\` và tên của bạn.

> [!IMPORTANT]
> Ngày nào Excel cũng mở add-in từ thư mục này. Vì vậy đừng để nó trong **Downloads**, đừng đặt vào OneDrive, và sau này đừng di chuyển hay xóa.

## 2. Cài

1. Mở thư mục mới và bấm đúp vào **Install**. Một cửa sổ mở ra và cho biết đã cài đến đâu.

   ![Trái: thư mục có file Install. Phải: cửa sổ cài đặt, có bốn bước và một thanh cho thấy tiến độ.](../images/install.png)

2. Trợ lý chạy bằng Python, một chương trình miễn phí. Nếu máy chưa có, cửa sổ sẽ hỏi để cài cho riêng bạn: bấm **Install Python**.
3. Đợi đến khi thấy chữ **Almost ready**. Lần đầu mất 1 đến 3 phút, mạng chậm thì lâu hơn. Cứ để cửa sổ mở, vì trong đó có luôn bước tiếp theo.

## 3. Thêm vào Excel

Bước này cũng chỉ làm một lần.

1. Mở Excel, vào **File > Options > Add-ins**. Ở dưới cùng, cạnh **Excel Add-ins**, bấm **Go...**

   <img src="../images/options.png" width="692" alt="Cửa sổ Options của Excel. 1: Add-ins. 2: nút Go.">

2. Bấm **Browse...**. Nhấn **Ctrl+V**: bộ cài đã chép sẵn đúng đường dẫn. Nhấn **Enter**.<br>
   Excel hỏi có chép file vào thư mục riêng của nó không? Bấm **No**.
3. **Claude x Databricks** đã có trong danh sách và được đánh dấu. Bấm **OK**.

   <img src="../images/addins.png" width="424" alt="Danh sách add-in. 1: Browse. 2: Claude x Databricks đã được đánh dấu. 3: OK.">

Một nút mới nằm bên phải thẻ **Home**. Hôm sau mở lại Excel, nút vẫn ở đó.

![Thẻ Home của Excel. Nhóm mới Claude có một nút, Claude x Databricks, với mũi tên nhỏ.](../images/ribbon.png)

## 4. Mở lần đầu

1. Mở một file Excel và bấm **Claude x Databricks**. Khung chat mở ra ở bên phải. Lần đầu tiên có thể mất nửa phút.
2. Khung chat giúp bạn hai việc: cài **Claude Code**, chương trình của Anthropic mà trợ lý cần để chạy, và đăng nhập Claude trong trình duyệt. Nếu bạn đang dùng Claude Code rồi thì không phải làm bước này.

   <img src="../images/setup.png" width="406" alt="Màn hình Get set up, có nút Install Claude Code và bên dưới là bước Sign in to Claude.">

3. Khi thấy dòng **What are we doing with this workbook today?** là đã sẵn sàng. Bạn có thể hỏi câu đầu tiên.

**Tiếp theo:** [kết nối Databricks](connect-databricks.md) nếu bạn muốn lấy dữ liệu từ đó, hoặc xem [hướng dẫn sử dụng](user-guide.md).

## Cập nhật bản mới

Bạn không cần làm gì cả. Add-in tự tải bản mới và cài khi bạn đóng Excel. Các chat, cài đặt, auto table và auto range giữ nguyên. Một dòng phía trên ô chat sẽ báo cho bạn biết.

<img src="../images/update.png" width="700" alt="Trái: một dòng phía trên ô chat báo bản 2.4.0 sẽ được cài khi bạn đóng Excel. Giữa: có gì mới, với nút Update now. Phải: tiến độ cập nhật.">

Không muốn chờ? Bấm **What is new**, rồi bấm **Update now**. Mất khoảng nửa phút, và bạn vẫn làm việc trong Excel được.

- Không thấy nút **Update now** nghĩa là phần nằm trong Excel cũng có bản mới. Phần này chỉ thay được khi Excel đã đóng.
- Nếu có lỗi, bạn vẫn giữ nguyên bản đang dùng, và khung chat cho biết lý do.
- Claude Code cũng được cập nhật mỗi ngày một lần, nhờ vậy bạn có các mô hình Claude mới nhất. Chúng xuất hiện từ chat tiếp theo.
- Muốn tự quyết định? Bỏ dấu ở **Settings > Version > Update automatically**.

**Cập nhật bằng tay**, dành cho bản 2.2.0 hoặc khi khung chat không tự làm được:

1. Đóng Excel.
2. Tải file ZIP mới, **Unblock** và giải nén như trên. Chép mọi thứ trong thư mục mới **Claude x Databricks** vào thư mục add-in của bạn và cho Windows thay thế các file. Cài đặt của bạn vẫn còn nguyên. Nếu dùng Git: `git pull`.
3. Bấm đúp vào **Install** trong thư mục add-in của bạn.

## Gỡ bỏ

1. Bấm đúp vào **Uninstall** trong thư mục.
2. Trong Excel, vào **File > Options > Add-ins > Go...** và bỏ dấu ở **Claude x Databricks**.
3. Đóng Excel và xóa thư mục. Cài đặt và thông tin đăng nhập Databricks của bạn cũng mất theo. Các file Excel của bạn không đổi.

Claude Code vẫn còn trên máy, vì có thể chương trình khác đang dùng. [Cách gỡ Claude Code](https://code.claude.com/docs/en/setup#uninstall-claude-code) (tiếng Anh)
