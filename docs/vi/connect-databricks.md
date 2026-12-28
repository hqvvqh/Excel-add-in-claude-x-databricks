# Kết nối Databricks

[Trang chủ](README.md) · [Cài đặt](install.md) · **Kết nối Databricks** · [Hướng dẫn sử dụng](user-guide.md) · [Hỏi đáp và xử lý lỗi](faq.md) · [English](../en/connect-databricks.md)

Databricks là nơi nhiều công ty lưu dữ liệu. Kết nối một lần, bạn có thể tải dữ liệu đó vào bảng và hỏi Claude về nó. Bạn không dùng Databricks? Bỏ qua trang này.

## Chọn cách nào?

Có hai cách kết nối. Cả hai cho ra cùng dữ liệu, với cùng tốc độ.

| | Sign in with SSO<br>(đăng nhập SSO) | Connect directly<br>(kết nối trực tiếp) |
|---|---|---|
| **Bạn làm gì** | Trình duyệt mở ra, bạn đăng nhập bằng tài khoản công ty như khi vào trang Databricks | Bạn dán một access token, tức là chìa khóa do bạn tạo trong Databricks |
| **Chọn khi nào** | Khi dùng được. Đây là cách dễ và an toàn nhất | Khi không dùng được SSO, hoặc IT đã đưa token cho bạn |
| **Dùng được bao lâu** | Tự gia hạn. Lâu không dùng thì đăng nhập lại | Đến khi token hết hạn. Khi đó bạn tạo token mới |

**Chưa chắc? Chọn SSO.** Sau này vẫn đổi được.

## Chuẩn bị: địa chỉ Databricks

Cách nào cũng cần địa chỉ workspace Databricks của bạn. Mở Databricks trong trình duyệt và sao chép địa chỉ trên thanh địa chỉ. Trang nào cũng được. Địa chỉ trông giống một trong hai dòng này:

```
https://adb-1234567890123456.7.azuredatabricks.net/...
https://my-company.cloud.databricks.com/...
```

Địa chỉ của bạn ngắn hơn, ví dụ `https://my-company.databricks.com`? Đó là địa chỉ chung cho mọi workspace của công ty, nên add-in không dùng được. Trong Databricks, mở **SQL Warehouses**, bấm vào warehouse của bạn, rồi **Connection details**, và sao chép **Server hostname**.

Rồi mở màn hình kết nối: trong khung chat, chọn thẻ **Auto tables** hoặc **Auto ranges** và bấm vào một trong hai cách. Hoặc vào **Settings > Connect to Databricks**.

## Cách 1: Đăng nhập SSO

![Ba bước. 1: chọn Sign in with SSO và dán địa chỉ workspace. 2: khung chat đợi trong lúc bạn đăng nhập. 3: chọn SQL warehouse.](../images/connect-sso.png)

1. Chọn **Sign in with SSO**, dán địa chỉ rồi bấm **Sign in**.
2. Trình duyệt mở ra. Bạn đăng nhập như mọi khi. Khi trang hiện **You are signed in**, đóng trang đó và quay lại Excel.
3. Chọn một [SQL warehouse](#sql-warehouse-nào) rồi bấm **Connect**.

## Cách 2: Kết nối trực tiếp

![Hai bước. 1: chọn Connect directly, dán địa chỉ workspace và access token. 2: dán HTTP path của SQL warehouse.](../images/connect-token.png)

**Trước tiên, tạo access token** trong Databricks:

1. Mở Databricks trong trình duyệt. Bấm tên của bạn ở góc trên bên phải, rồi chọn **Settings**.
2. Chọn **Developer**. Cạnh **Access tokens**, bấm **Manage**.
3. Bấm **Generate new token**. Đặt một cái tên dễ nhận ra, ví dụ *Excel*, và chọn thời hạn: dài nhất một năm, còn nếu không chọn thì chỉ 14 ngày. Nếu được hỏi scope, chọn **BI Tools**. Rồi bấm **Generate**.
4. Sao chép token. Databricks chỉ hiện token một lần.
5. Sao chép cả HTTP path của [SQL warehouse](#sql-warehouse-nào). Mở **SQL Warehouses**, bấm vào warehouse của bạn, rồi **Connection details**.

**Sau đó kết nối** trong khung chat:

1. Chọn **Connect directly**. Dán địa chỉ và token, rồi bấm **Connect**.
2. Dán **HTTP path** rồi bấm **Connect**. Bạn thấy danh sách SQL warehouse thay vì ô này? Vậy là token của bạn được xem danh sách: hãy chọn một cái.

Databricks sẽ xóa token không ai dùng trong 90 ngày. Khi đó bạn tạo token mới.

> [!WARNING]
> Access token giống như mật khẩu. Chỉ dán ở màn hình này: không dán vào chat, không ghi vào ô Excel, không gửi qua email. Windows mã hóa token trên máy bạn, và Claude không bao giờ thấy nó. Nếu có thể người khác đã thấy token, hãy xóa nó trong Databricks, ở chính trang bạn đã tạo.

Không thấy nút tạo token? Vậy là công ty bạn không cho dùng token. Hãy dùng SSO.

## SQL warehouse nào?

SQL warehouse là bộ máy trong Databricks chạy các câu truy vấn của bạn. Nếu chỉ có một, add-in tự chọn. Nếu có nhiều, hãy hỏi đồng nghiệp xem nhóm bạn dùng cái nào.

Không có trong danh sách? Bấm **My warehouse is not in the list** và dán **HTTP path** của nó. Để tìm HTTP path trong Databricks: mở **SQL Warehouses**, bấm vào warehouse của bạn, rồi **Connection details**.

## Nhóm của bạn đã chuẩn bị sẵn

Trên một số máy có thêm lựa chọn thứ ba, **Use your team's connection**. Nhóm của bạn đã chuẩn bị sẵn, nên hãy chọn cách này. Bạn không phải điền gì.

## Đổi hoặc ngắt kết nối

Vào **Settings > Change connection**. Ở đó bạn có thể chọn SQL warehouse khác, kết nối theo cách khác, hoặc ngắt kết nối. Khi ngắt, thông tin đăng nhập được xóa khỏi máy này. Các bảng vẫn giữ dữ liệu đang có.

## Không kết nối được

| Add-in báo | Bạn làm gì |
|---|---|
| **This is not the address of a Databricks workspace**<br>Không đúng địa chỉ | Sao chép nguyên địa chỉ từ trình duyệt, trong lúc bạn đang đăng nhập Databricks. Trong đó có `azuredatabricks.net`, `cloud.databricks.com` hoặc `gcp.databricks.com` |
| **This address does not belong to one workspace**<br>Địa chỉ này không phải của một workspace | Đây là địa chỉ chung cho mọi workspace của công ty. Trong Databricks, mở **SQL Warehouses**, bấm vào warehouse của bạn, rồi **Connection details**, và sao chép **Server hostname** |
| **Databricks cannot be reached**<br>Không tới được Databricks | Kiểm tra internet. Nhiều công ty chỉ cho vào từ văn phòng hoặc qua VPN. Lúc này trình duyệt có mở được Databricks không? |
| **Nobody signed in**<br>Chưa ai đăng nhập | Trang trong trình duyệt chỉ đợi 5 phút. Bấm **Sign in** lần nữa |
| **Databricks did not sign you in**<br>Databricks không cho đăng nhập | Thử lại một lần. Nếu vẫn vậy, hỏi người quản trị Databricks xem ứng dụng khác có được đăng nhập không. Hoặc kết nối trực tiếp bằng token |
| **Databricks did not accept this**<br>Databricks không nhận token | Sao chép lại token, đủ cả dòng. Cũng có thể token đã hết hạn, hoặc thuộc workspace khác |
| **You are signed in, but there is no SQL warehouse that you may use**<br>Không có SQL warehouse nào cho bạn | Nhờ người quản trị Databricks cấp quyền cho bạn trên một SQL warehouse (quyền tên là *Can use*) |
| **Your Databricks account does not have access to this data**<br>Tài khoản của bạn không có quyền xem dữ liệu này | Nhờ nhóm dữ liệu cấp quyền. Bạn đang dùng access token, và câu truy vấn có dùng hàm do công ty bạn tạo? Token có scope BI Tools không chạy được hàm đó. Khi đó hãy đăng nhập bằng SSO |
| **Your Databricks sign-in has ended**<br>Phiên đăng nhập đã hết | Bấm **Connect to Databricks** và đăng nhập lại. Các bảng và thiết lập vẫn còn nguyên |

Người quản trị Databricks cần thêm chi tiết? Gửi cho họ trang [For IT](../en/for-it.md) (tiếng Anh).
