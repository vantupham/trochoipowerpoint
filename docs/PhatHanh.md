# Ghi chú phát hành

## Phiên bản 4.0 (tháng 12/2026): lời khen tự ẩn sau 5 giây

- Lời khen có nhân vật, khung "Đúng hết rồi / Ghép xong", thông báo thắng của Kéo co, Đua về đích, Tìm từ: hiện, nhún nhảy rồi **tự ẩn sau 5 giây**, không còn che kết quả. Khung đáp án đúng (viền xanh, ô số đúng...) vẫn giữ nguyên.
- Trò dùng hiệu ứng (Tìm hình giống nhau, Ghép hình với bóng, Đếm và chọn số, Nhận biết, Nghe tiếng đoán vật ở cách chơi Bấm): lời khen tự mờ đi sau khoảng 5 giây, không cần macro.
- Trò có macro dùng bộ hẹn giờ của Windows: trong 5 giây đó vẫn bấm, kéo bình thường; thoát trình chiếu thì mọi lời khen đang hiện được ẩn ngay để không bị lưu vào bài.
- Kéo co và Đua về đích ghi nhận đội thắng bằng thẻ ẩn của slide, nên khi thông báo đã ẩn thì vẫn không kéo tiếp hay đổi đội thắng; bấm Đặt lại để chơi ván mới.
- Tạo lại trò để dùng bản mới.

## Phiên bản 3.9 (tháng 12/2026): Ném bóng vào rổ giống thật hơn

- Quả bóng rổ có gân: đường ngang, đường dọc qua tâm và hai đường gân cong hai bên.
- Khi kéo, quả bóng giữ nguyên hình tròn có gân (trước đây hiện thành ô vuông màu cam). Bóng được kéo trực tiếp trên slide.
- Thả đúng rổ: bóng bay vòng cung lên trên vành rổ, rơi nhanh dần xuyên qua vành, chui vào sau lưới và nhỏ dần, lưới rung rồi bóng biến mất. Sai thì bóng bật về như cũ.
- Phần chạy kéo thả hỗ trợ mục kéo là một nhóm hình (bấm vào phần nào của nhóm cũng kéo cả nhóm).
- Tạo lại trò để có quả bóng mới.

## Phiên bản 3.8 (tháng 12/2026): gói cài đặt cho giáo viên

- Gói phát hành mới `TroChoiLopHoc-<phiên bản>-CaiDat.zip`: add-in dựng sẵn, giáo viên chỉ giải nén và bấm đúp **1_CaiDat.bat**, không cần chạy DongGoi.bat. Kèm SHA256SUMS.txt để kiểm tra tệp tải về.
- Trình cài mới tự kiểm tra từng bước (ĐẠT, CẢNH BÁO, LỖI bằng tiếng Việt) và ghi nhật ký vào Documents\TroChoiLopHoc\caidat_log.txt:
  - gỡ dấu "tải từ Internet" cho cả gói (PowerPoint từ bản 2206 chặn hẳn macro trong tệp tải về);
  - báo khi chưa giải nén, khi máy chưa có PowerPoint, khi quản trị viên đã chặn macro;
  - chờ đóng PowerPoint, cài đè khi cập nhật và báo lên từ phiên bản nào; thư viện và mặc định của bạn giữ nguyên;
  - đặt thư mục cài và thư mục mới **Documents\Bài giảng có trò chơi** là vị trí tin cậy: lưu bài .pptm ở đây thì macro chạy ngay;
  - hỏi quyền chèn macro (AccessVBOM) kèm giải thích rủi ro, hỏi lại mỗi lần cài để đổi ý;
  - tự kiểm tra tệp và registry, hỏi mở PowerPoint ngay.
- Trình gỡ **2_GoCaiDat.bat** (cũng chép vào thư mục cài thành GoCaiDat.bat): gỡ add-in và hai vị trí tin cậy, hỏi tắt quyền chèn macro, hỏi trước khi xóa thư viện.
- Nút mới **Kiểm tra cài đặt** trên thẻ Trò chơi lớp học: phiên bản, thư mục cài, tệp đi kèm, vị trí tin cậy, quyền chèn macro (kiểm tra thật), và mở trang tải bản mới nhất.
- DongGoi.bat nay tạo luôn thư mục phát hành, file zip và mã SHA-256 trong dist\.
- Hướng dẫn cài đặt HuongDanCaiDat.pdf (ảnh chụp màn hình thêm sau) và DocTruoc.txt viết lại.

## Phiên bản 3.7 (tháng 12/2026): bảng nhập liệu gọn trong slide

- Slide bảng nhập liệu của mọi trò tự xếp lại sau khi tạo, dựa trên chiều cao thật của bảng nên không tràn khỏi slide:
  - Bảng tùy chọn: cột tên rộng hơn, dòng "Gõ số: 1 = …" chữ nhỏ hơn tên tùy chọn; trò nhiều tùy chọn thì chữ nhỏ dần cho bảng không quá nửa slide.
  - Phần hướng dẫn bên trái tự thu nhỏ chữ cho vừa ô, không đè lên bảng.
  - Bảng nội dung: cột rộng theo độ dài nội dung (cột câu hỏi rộng, cột đáp án ngắn hẹp), bớt dòng trống thừa rồi mới thu nhỏ chữ (12 → 7) khi dữ liệu dài.
  - Khung Gợi ý tùy chỉnh và khung "Dán ảnh bí ẩn" xếp theo chỗ còn lại; thiếu chỗ thì khung Gợi ý được bỏ (nội dung vẫn có trong Gợi ý của từng trò).
- Áp dụng cả khi Nhập Excel, Đổi trò và mở từ Thư viện.
- Slide nhập liệu đã tạo trước đây không tự đổi; tạo slide nhập liệu mới (hoặc Lưu vào thư viện rồi mở lại) để có bố cục mới.

## Phiên bản 3.6 (tháng 12/2026): Ai nhanh hơn đếm ngược số giây

- **Ai nhanh hơn**: bấm BẮT ĐẦU thì số giây giảm dần từng giây (15, 14, 13… 0) cùng lúc với đồng hồ chạy; 5 giây cuối số chuyển sang màu đỏ; về 0 thì hiện HẾT GIỜ. Không cần macro, chạy được với .pptx.
- Kiểu vòng tròn: số giây nằm chính giữa vòng tròn (số to, chữ "giây" nhỏ bên dưới). Kiểu thanh ngang: số giây căn giữa ô bên phải thanh.
- Câu trên 120 giây thì số nhảy 5 giây một lần (trên 300 giây: 10 giây một lần) để bài không quá nặng.
- Tạo lại trò để dùng cách đếm mới.

## Phiên bản 3.5 (tháng 12/2026): lời khen có nhân vật nhún nhảy

- Khi làm đúng, thay dải băng chỉ có chữ bằng **nhân vật dễ thương** (bạn học sinh giơ tay reo hò; trò Mầm non là bạn thú) kèm bong bóng lời khen ngẫu nhiên: Giỏi quá!, Tuyệt vời!, Đúng rồi! Hoan hô!, Xuất sắc!, Bé giỏi lắm!… và ngôi sao. Nhân vật nhún nhảy lên xuống khi hiện ra.
- Thông báo **Đúng hết rồi** của các trò kéo thả (và **Ghép xong** của Ghép tranh) thành khung lớn ở giữa slide có nhân vật và lời khen; bấm vào để ẩn như trước.
- Áp dụng cho: Tìm hình giống nhau, Ghép hình với bóng, Đếm và chọn số, Nhận biết chữ số màu, Nghe tiếng đoán vật, Gắn nhận hình, Cho thú ăn, Ném bóng vào rổ, Cân thăng bằng, Đi chợ và mọi trò kéo thả.
- Nếu đã đặt Lời khen riêng trong Tùy chỉnh giao diện, bong bóng dùng lời khen của bạn.

## Phiên bản 3.4 (tháng 12/2026): sửa lỗi tạo Lật cặp tìm hình

- Sửa lỗi "Cannot apply action settings to this shape" khi tạo **Lật cặp tìm hình** (cách chơi Tự động chấm). Add-in dò mọi hình trên slide giới thiệu để tìm nút BẮT ĐẦU, và hình nhân vật vẽ tay không đọc được thiết lập bấm. Nay add-in tìm thẳng nút BẮT ĐẦU theo tên.
- Sửa cùng lỗi tiềm ẩn ở **Thoát hiểm**.

## Phiên bản 3.3 (tháng 12/2026): ba trò kéo thả tư duy (47 trò)

- **Cân thăng bằng** (nhóm Tư duy): đĩa trái có sẵn một vật và khối lượng; kéo quả cân vào đĩa phải, đòn cân nghiêng theo tổng thật và hai đĩa lên xuống. Cân bằng thì có lời khen. Kéo quả cân ra ngoài để bỏ bớt. Add-in kiểm tra trước là có cách chọn quả cân đúng; ĐÁP ÁN đặt sẵn bộ quả cân ít nhất.
- **Đi chợ** (nhóm Tư duy): món hàng có giá; kéo tờ tiền Việt Nam (vẽ theo màu mệnh giá, không chụp tiền thật) vào ví. Ví báo Đã đưa bao nhiêu, Chưa đủ tiền, đủ thì khen, thừa thì hỏi người bán trả lại bao nhiêu. Chọn được loại tờ tiền và số tờ mỗi loại.
- **Trục thời gian** (nhóm Tư duy): 3–8 sự kiện xáo trộn ở trên; trục vẽ đúng tỉ lệ năm, mỗi mốc có ô thả. Kéo thẻ vào đúng mốc thì thẻ nằm gọn và hiện năm. Dùng được cho trục số (năm âm, số lẻ).
- Phần chạy có thêm cách chơi tính tổng (đĩa cân, ví tiền) và kiểu thẻ nằm lại ở mốc khi đúng.

## Phiên bản 3.2 (tháng 12/2026): ba trò kéo thả mới (44 trò)

- **Cho thú ăn** (nhóm Mầm non): bạn thú hỏi trong bong bóng lời thoại, kéo món ăn có đáp án đúng vào miệng bạn. Đúng thì món ăn trượt vào miệng, bạn thú nhún nhảy và có lời khen; sai thì bạn lắc đầu, món ăn bật về. Chọn được bạn thú (8 bạn hoặc mỗi câu một bạn).
- **Ghép tranh** (nhóm Ghép nối): mỗi dòng một bức tranh, cắt thành 4, 6, 9 hoặc 12 mảnh xáo trộn bên phải. Kéo mảnh vào đúng ô thì mảnh nằm gọn trong khung. Ghép đủ thì hiện lời khen và tên tranh. Có thể hiện tranh mờ làm mẫu trong khung.
- **Ném bóng vào rổ** (nhóm Đố vui): 2–4 rổ mang đáp án A–D. Kéo quả bóng vào rổ đúng thì bóng lọt lưới, lưới rung, đáp án đúng được khoanh xanh; sai thì bóng bật về. Dùng chung cột với Trắc nghiệm loại trừ, tráo được phương án.
- Cả ba trò cần lưu .pptm, có Khi kéo sai (trả về ngay hoặc để nguyên, bấm Kiểm tra), ĐÁP ÁN và Làm lại.
- Phần chạy kéo thả có thêm hiệu ứng riêng của ô thả (ăn, bóng vào rổ) và rung hình đi kèm khi thả sai.

## Phiên bản 3.1 (tháng 12/2026): kéo thả cho 4 trò nữa

- Thêm tùy chọn Cách chơi (Bấm | Kéo thả, mặc định Kéo thả) và Khi kéo sai cho 4 trò:
  - **Điền từ còn thiếu:** kéo thẻ từ thả vào câu; đúng thì câu hiện từ đã điền, từ sai bật về.
  - **Ghép hình với bóng:** kéo con vật, đồ vật thả vào đúng cái bóng; khớp thì bóng hiện màu thật và có lời khen.
  - **Gắn nhãn hình:** kéo tên trong ngân hàng từ thả vào vòng tròn nét đứt quanh ghim số; đúng thì nhãn hiện cạnh ghim.
  - **Đếm và chọn số:** kéo thẻ số thả vào ô dấu hỏi.
- Trò kéo thả cần lưu .pptm như các trò kéo thả khác. Bài cũ chưa có dòng Cách chơi thì vẫn dùng cách bấm như trước.
- Phần chạy kéo thả bỏ qua các thẻ nhiễu (từ sai, số sai) khi đếm điểm và khi bấm ĐÁP ÁN.

## Phiên bản 3.0 (tháng 12/2026): trò thứ 41, Lật cặp tìm hình

- Trò mới **Lật cặp tìm hình** (nhóm Ghép nối, kiểu Trúc xanh): lưới ô đánh số che một ảnh bí ẩn. Lật hai ô trùng cặp thì ô biến mất, lộ dần ảnh; cuối cùng đoán từ khóa.
- Bảng nhập: Thẻ thứ nhất, Thẻ ghép đôi (trống thì hai ô giống hệt), 4–10 cặp, dùng được hình (Chèn hình). Ảnh bí ẩn dán vào slide nhập liệu; không có ảnh thì từ khóa nằm dưới các ô.
- Luật chơi: Từ khóa, Số đội (1–4), Điểm mỗi cặp, Điểm đoán đúng từ khóa, Cách chơi.
  - Cách chơi 2, Tự động chấm (mặc định, cần lưu .pptm): trùng cặp thì ô thu nhỏ rồi biến mất và đội được cộng điểm; không trùng thì ô rung, úp lại sau 2 giây và chuyển lượt. Bấm ô Lượt để bỏ lượt, bấm ô điểm của đội để cộng điểm từ khóa, bấm TỪ KHÓA để mở hết ảnh. Hết cặp thì báo đội dẫn đầu. Nút BẮT ĐẦU và Chơi lại đặt lại bảng.
  - Cách chơi 1, Giáo viên tự lật (không macro): bấm số để lật, bấm ô để ô biến mất, bấm ↺ để úp lại.
- Có đủ gợi ý (thẻ Ý tưởng), ghi chú giáo viên, phiếu học tập dạng nối cặp, trang trong file Excel mẫu, biểu tượng ribbon.
- Thẻ Luật chơi của hộp Tùy chỉnh xếp gọn mỗi tùy chọn một hàng khi trò có từ 4 tùy chọn trở lên.

## Phiên bản 2.7 (tháng 12/2026): sửa Xếp chữ kéo thả

- Sửa lỗi kéo chữ cái vào đúng ô nhưng ô vẫn trắng: ô được vẽ sau nên che mất chữ. Giờ các chữ cái luôn nằm trên ô, chữ tha vào ô nào thì hiện rõ ở ô đó.
- Áp dụng chung cho mọi trò kéo thả: mục vừa tha vào ô luôn được đưa lên trên cùng.
- Trò đã tạo trước đây: bấm Tạo / Cập nhật lại để áp dụng.

## Phiên bản 2.6 (tháng 12/2026): thông tin tác giả

- Hộp Hướng dẫn có thêm phần cuối: Tác giả Phạm Văn Tú, kênh YouTube @phamvantu (video hướng dẫn) và địa chỉ tải miễn phí https://github.com/vantupham/trochoipowerpoint.

## Phiên bản 2.5 (tháng 12/2026): mũi tên trên nút là tam giác đều

- Nút Tiếp, Bắt đầu, Kết thúc, Quay lại không dùng ký tự ► / ◄ nữa (ký tự này có 2 cạnh dài, 1 cạnh ngắn). Add-in vẽ một hình tam giác đều riêng, cùng màu chữ, đặt ngay sau (hoặc trước) chữ; chữ và tam giác được căn giữa trên nút.
- Bấm vào tam giác cũng chuyển slide như bấm vào nút.
- Nút đang ẩn, nút chạy macro hoặc nút có hiệu ứng động vẫn giữ ký tự, nhưng đổi sang ▶ / ◀ (phông Segoe UI Symbol) cân đối hơn.
- Trò đã tạo trước đây: bấm Tạo / Cập nhật lại để áp dụng.

## Phiên bản 2.4 (tháng 12/2026): kéo thả là mặc định

- Phân loại, Sắp xếp thứ tự, Nối cặp và Xếp chữ tạo mới đều chọn sẵn Cách chơi = **Kéo thả**. Cần lưu bài dạng .pptm (add-in nhắc khi tạo xong).
- Muốn chơi không cần macro: Tùy chỉnh > Luật chơi > Cách chơi = Bấm (hoặc gõ 1 ở ô Cách chơi trên slide nhập liệu).
- Trò đã tạo từ bản cũ giữ nguyên cách chơi đang chọn. Nếu thầy cô đã "Lưu làm mặc định của tôi" với Cách chơi = Bấm thì mặc định đó vẫn được dùng.

## Phiên bản 2.3 (tháng 12/2026): Xếp chữ kéo thả

- Xếp chữ có cách chơi mới **Kéo thả** (mặc định cho trò tạo mới; cần lưu bài dạng .pptm): học sinh kéo từng chữ cái xáo trộn thả vào các ô bên dưới. Chữ đúng nằm gọn trong ô, chữ sai lắc rồi quay về. Có điểm "Đúng: 3/6", nút ĐÁP ÁN xếp tất cả, nút Làm lại.
  - Chữ cái lặp lại (ví dụ hai chữ O) thả vào ô O nào cũng được; mỗi ô chỉ nhận một chữ.
  - Khi kéo sai = "Để nguyên, bấm Kiểm tra": chữ nằm vào ô vừa thả, bấm KIỂM TRA mới chấm; chữ sai quay về.
  - Muốn cách cũ (bấm ĐÁP ÁN hiện lần lượt, không cần macro): thẻ Luật chơi > Cách chơi = Bấm. Trò Xếp chữ tạo từ bản cũ vẫn giữ cách Bấm.

## Phiên bản 2.2 (tháng 12/2026): tùy chọn chung cho mọi trò, mẫu mang theo giao diện

Thẻ Luật chơi có thêm phần **Tùy chọn chung**:
- **Thứ tự câu hỏi: Tráo mỗi lần tạo lại.** Bảng nhập liệu giữ nguyên, chỉ thứ tự trên slide thay đổi. Tắt sẵn ở các trò mà thứ tự có ý nghĩa (Sắp xếp, Ô chữ, Leo thang, Bảng ô điểm, Kho báu, Gắn nhãn...).
- **Thứ tự phương án A, B, C, D: Tráo** (Trắc nghiệm loại trừ, Đố hình, Leo thang). Đáp án đúng tự đổi chữ cái theo.
- **Giờ cho mỗi câu** (10 đến 120 giây): ở mỗi slide có số câu, một thanh mỏng ở mép dưới tự rút dần khi vào slide; hết giờ hiện HẾT GIỜ! ở giữa phía dưới. Không áp dụng cho Ai nhanh hơn (đã có đồng hồ riêng) và các trò công cụ.
- Lưu làm mặc định của tôi cũng lưu ba tùy chọn này.

Thư viện (.tcl) giờ là **mẫu mang đủ tùy chỉnh**: ngoài nội dung, hình, phông, nhãn như trước, file còn chứa ảnh nền và logo của Giao diện của tôi. Đồng nghiệp mở file là có đủ giao diện, không cần chép ảnh riêng.

## Phiên bản 2.1 (tháng 12/2026): Giao diện của tôi, lời khen riêng

Thẻ mới **Của tôi** trong hộp Tùy chỉnh:
- **Màu riêng**: màu nền, màu chính (thanh tiêu đề, nút), màu nhấn. Chọn trong 18 màu có sẵn hoặc gõ mã #RRGGBB. Để "Theo giao diện" thì dùng màu của giao diện đang chọn. Ô xem trước đổi theo ngay.
- **Ảnh nền**: chọn một ảnh (nên nhạt màu, khổ ngang); khi có ảnh nền, các hình trang trí ở mép slide được bỏ.
- **Logo trường**: hiện ở mọi slide của trò, đặt ở góc trên phải (trong thanh tiêu đề), góc dưới trái hoặc góc dưới phải.
- **Lời khen và lời động viên**: mỗi dòng một câu, add-in chọn ngẫu nhiên. Lời khen thay cho "Chính xác!" (Đúng hay sai), "Giỏi quá!" (trò mầm non), "Tuyệt vời! Đúng hết rồi!" (Phân loại, Sắp xếp); lời động viên thay cho "Chưa đúng, thử lại nhé!".
- **Lưu / Nạp giao diện**: lưu tất cả mục trên kèm giao diện gốc và phông chữ thành tệp .thm trong Documents\TroChoiLopHoc\giaodien. Ảnh nền và logo được chép vào cùng thư mục, nên gửi cả thư mục cho đồng nghiệp là dùng được.
- "Lưu làm mặc định của tôi" cũng lưu các mục này cho mọi trò tạo sau.

## Phiên bản 2.0 (tháng 12/2026): giữ phần sửa tay, khóa slide

- **Giữ hình tự thêm khi tạo lại.** Chữ, hình, mũi tên, ảnh thầy cô tự chèn lên slide trò chơi được chép sang slide mới cùng thứ tự khi bấm Tạo / Cập nhật. Phần Ghi chú (Notes) viết thêm cũng được giữ. Hiệu ứng động gắn trên các hình tự thêm thì không chép được: cần đặt lại.
  - Chỉ áp dụng cho trò tạo từ bản 2.0 trở đi (add-in cần đánh dấu hình nào do nó vẽ). Trò cũ: bấm Tạo / Cập nhật một lần, những lần sau sẽ giữ.
- **Nút Khóa / mở khóa slide** (nhóm Thao tác). Slide đã khóa giữ nguyên hoàn toàn khi tạo lại: chữ đã sửa, hình đã dời, hiệu ứng đã đổi. Các nút chuyển slide (về bảng, sang câu hỏi) được nối lại với slide mới.
  - Slide khóa không nhận nội dung mới từ bảng nhập liệu. Muốn cập nhật thì mở khóa rồi tạo lại.
  - Nếu bảng nhập liệu bớt dòng, slide khóa không còn slide tương ứng sẽ được đặt ở cuối trò.
- Thông báo sau khi tạo cho biết đã giữ bao nhiêu hình và bao nhiêu slide khóa.

## Phiên bản 1.9 (tháng 12/2026): bộ nhân vật đợt 2 và 3

- 8 con vật cho trò mầm non: mèo, cún, thỏ, gấu, gà con, ếch, heo, voi (vẽ bằng hình của PowerPoint, không cần ảnh).
  - Chọn đúng: ba ngôi sao, mặt cười và một con vật ngẫu nhiên cùng vui mừng.
  - Slide kết thúc của trò mầm non: Cú Mèo cùng hai con vật bên chiếc cúp.
- Nhà thám hiểm (mũ rộng vành, ba lô) cho Phòng thoát hiểm, Kho báu, Mê cung:
  - Phòng thoát hiểm: đứng cạnh cửa chỉ tay; thoát ra thì hai bạn nhảy mừng.
  - Kho báu: đứng trên đường, ngay trước trạm đang mở, đi dần theo bản đồ; tìm thấy kho báu thì hai bạn reo mừng.
  - Mê cung: đứng chỉ vào các cửa; vào ngõ cụt thì buồn.
  - Slide mở đầu và kết thúc của ba trò này cũng dùng nhà thám hiểm.
- Leo thang câu hỏi: một bạn nhỏ đứng ở bậc đang chơi, mỗi câu leo lên một bậc (thang hẹp lại một chút để có chỗ).
- Ai nhanh hơn: một bạn đang chạy ở cuối slide.
- Bảng mẫu nhân vật (nút trong thẻ Nhân vật) có thêm trang 2: 8 con vật và nhà thám hiểm ở 6 tư thế.
- Tắt nhân vật (thẻ Nhân vật) thì các trò này như bản trước.

## Phiên bản 1.8 (tháng 12/2026): phiếu in, phụ lục gợi ý, hoàn tất đợt B

- Nút mới **In phiếu học tập** (nhóm Thao tác). Chọn một trò rồi bấm: add-in tạo một tệp mới khổ A4 gồm phiếu cho học sinh (có dòng Họ tên, Lớp) và trang đáp án cho giáo viên. In hoặc lưu PDF từ tệp đó; bài giảng gốc không đổi.
  - Hỏi đáp (Kéo co, Trồng cây, Hái quả, Hộp quà, Mảnh ghép, Ai nhanh hơn, Cờ ôn tập, Bảng ô điểm, Kho báu, Phòng thoát hiểm, Thẻ ghi nhớ): câu hỏi kèm dòng trả lời.
  - Đúng hay sai: ô Đúng □ Sai □. Trắc nghiệm, Leo thang, Đố hình: A, B, C, D. Hai thật một giả, Mê cung, Nhận biết, Điền từ: chọn đáp án.
  - Ô chữ: ô trống theo số chữ cái và dòng từ khóa. Xếp chữ: chữ cái bị đảo. Đoán chữ: gạch trống.
  - Nối cặp, Lật thẻ: hai cột để nối. Phân loại: viết mục vào dòng của nhóm. Sắp xếp: ghi thứ tự.
  - Hình ở cột câu hỏi được chép sang phiếu. Các trò chơi bằng màn hình (Vòng quay, Bốc thăm, Bảng điểm...) không có phiếu.
- **Phụ lục in được** `PhuLuc_GoiY_40_tro.pdf` (13 trang A4) đặt cạnh add-in: thẻ gợi ý của cả 40 trò để tra nhanh khi soạn bài.
- Ai nhanh hơn: tùy chọn **Kiểu đồng hồ**, mặc định Vòng tròn: đĩa màu bị quét dần theo chiều kim đồng hồ, số giây ở giữa. Chọn Thanh ngang để dùng kiểu cũ; bài cũ giữ thanh ngang.
- Ô chữ: ô chưa mở có gạch chân mờ để học sinh thấy rõ số chữ cái.
- Trò mầm non: Cú Mèo có bong bóng lời thoại ở slide mở đầu ("Chào các bé! Mình cùng chơi nhé!") và slide kết thúc; chọn đúng được khen bằng ba ngôi sao và mặt cười thay cho chữ.
- Sửa: nút Hướng dẫn ở bản 1.7 vẫn ghi phiên bản 1.6.

## Phiên bản 1.7 (tháng 12/2026): nội dung mẫu theo môn, danh sách lớp

- Thẻ mới "Nội dung" trong hộp Tùy chỉnh.
- Nạp mẫu theo môn: chọn Toán, Tiếng Việt, Khoa học hoặc Tiếng Anh rồi bấm Nạp mẫu; bảng nhập liệu được thay bằng bộ câu hỏi mẫu hợp với kiểu trò (hỏi đáp, đúng sai, trắc nghiệm, phân loại, sắp xếp, ghép cặp, ô chữ) và trò được tạo lại. Có 28 bộ mẫu trong tệp MauTheoMon.txt.
- Bộ mẫu của riêng bạn: thêm mục vào tệp Documents\TroChoiLopHoc\mau_cua_toi.txt, cùng định dạng với MauTheoMon.txt; mục của bạn hiện cùng danh sách môn.
- Danh sách lớp (Bốc thăm, Vòng quay, Công cụ lớp học, Bảng điểm, Đua về đích): gõ tên học sinh vào cột đầu bảng, đặt tên danh sách (ví dụ Lớp 3A) rồi bấm Lưu danh sách. Lần sau chọn danh sách và bấm Nạp vào bảng là xong. Danh sách lưu trong Documents\TroChoiLopHoc\lop, mỗi dòng một tên.
- Sửa: nhập dữ liệu từ Excel không còn làm mất tùy chỉnh (phông, nhãn, nhân vật) của trò.

## Phiên bản 1.6 (tháng 12/2026): giao diện đợt C, gợi ý đủ 40 trò

- Slide mở đầu mới cho mọi trò: tên trò cỡ lớn, các bước chơi đánh số 1, 2, 3, nút BẮT ĐẦU; bên phải có bạn nhỏ vẫy chào (trò mầm non: Cú Mèo).
- Slide kết thúc mới: HOÀN THÀNH!, cúp ở giữa, hai bạn nhảy mừng (mầm non có Cú Mèo); pháo giấy chỉ ở dải trên cùng, không đè lên chữ. Tắt nhân vật thì dùng ngôi sao như cũ.
- Âm thanh (thẻ Giao diện, mặc định Tắt): bật thì có tiếng chuông ở slide mở đầu, tiếng vỗ tay ở slide kết thúc (âm có sẵn của PowerPoint).
- Gợi ý tùy chỉnh đầy đủ cho cả 40 trò (thẻ Ý tưởng): dùng để làm gì, 3 ý tưởng có nút Thử ngay, bấm vào đâu, mẹo nhập, ví dụ theo môn, khi lên lớp.
- Phần Ghi chú (Notes) của slide đầu mỗi trò có gợi ý cho giáo viên: dùng để làm gì, cách dẫn dắt khi lên lớp, mẹo nội dung.

## Phiên bản 1.5 (tháng 12/2026): giao diện đợt B

- Thanh tiến độ mảnh dưới thanh tiêu đề ở mọi slide có số câu (Câu 3/10, Trạm 2/5...).
- Phương án A, B, C, D có màu và hình ký hiệu cố định (▲ đỏ, ◆ xanh dương, ● cam, ■ xanh lá): Trắc nghiệm loại trừ, Đố hình, Leo thang; Điền từ dùng cùng bộ ký hiệu.
- Bấm phương án sai: ô mờ đi kèm dấu ✖ (thay cho hộp xám gạch ngang). Đúng: nền xanh kèm dấu ✔. Hộp phản hồi Đúng hay sai cũng có dấu ✔ / ✖.
- Kéo thả (Phân loại, Sắp xếp): vùng thả viền nét đứt kèm chữ mờ "Thả vào đây".
- Màu đội cố định (đỏ, xanh dương, xanh lá, vàng cam, tím...) dùng chung cho Bảng điểm, Đua về đích, Cờ ôn tập, Kéo co và áo nhân vật.
- Bảng điểm: vương miện vàng hiện trên đội đang dẫn đầu (cần macro, như các nút cộng trừ điểm).
- Hộp quà bí mật, Hái quả, Bảng ô điểm: tùy chọn mới **Đánh dấu ô đã mở** ở thẻ Luật chơi (mặc định Không). Bật thì ô đã mở mờ đi kèm dấu ✔, góc trên có bộ đếm "Còn N ô", nút Đặt lại xóa dấu. Cần lưu bài dạng .pptm; dấu được lưu cùng bài nên đầu tiết hãy bấm Đặt lại.

## Phiên bản 1.4 (tháng 12/2026): gợi ý tùy chỉnh cho từng trò

- Thẻ thứ sáu **Ý tưởng** trong hộp Tùy chỉnh: trò dùng để làm gì, các cách biến tấu, bấm vào đâu, mẹo nhập nội dung, ví dụ theo môn (Toán, Tiếng Việt, Khoa học, Tiếng Anh) và mẹo khi lên lớp.
- Nút **Thử ngay**: điền sẵn các ô (tên đội, số bước, giao diện, cỡ chữ, ngôn ngữ, nhân vật...) theo ý tưởng đang chọn, xem ngay ở ô xem trước. Chưa áp dụng cho đến khi bấm Áp dụng.
- Nút **Lưu ý tưởng của tôi**: ghi thiết lập đang chọn vào `Documents\TroChoiLopHoc\goiy_cua_toi.txt`. Ý tưởng của thầy cô có dấu ★, cập nhật add-in không làm mất.
- Khung **Gợi ý tùy chỉnh** trên slide nhập liệu (slide ẩn, không trình chiếu): 1 đến 3 mẹo nhập và một ý tưởng.
- Rê chuột vào nút trò trên Ribbon: thấy một ý tưởng biến tấu nổi bật của trò đó.
- Gợi ý đầy đủ cho 10 trò: Kéo co, Trắc nghiệm loại trừ, Đúng hay sai, Bốc thăm, Vòng quay, Bảng điểm, Hộp quà, Ô chữ, Phân loại, Ai nhanh hơn. 30 trò còn lại có một ý tưởng nhanh; gợi ý đầy đủ ở bản 1.5.
- Nội dung gợi ý nằm trong file `GoiY.txt` cạnh add-in, sửa bằng Notepad được, không cần đóng gói lại.

## Phiên bản 1.3 (tháng 12/2026): giao diện mới, đợt A

- Giao diện phẳng: bỏ chuyển sắc, bỏ viền trắng dày, bóng đổ rất nhẹ; nền một màu, hình trang trí chỉ ở mép slide.
- Phông Segoe UI cho mọi giao diện (có sẵn trên Windows, đủ dấu tiếng Việt).
- Cỡ chữ theo bậc cố định, các ô cùng vai trò có cùng cỡ chữ.
- Thanh tiêu đề căn trái theo lề 5%, vạch màu nhấn mảnh.
- Nút thống nhất mọi trò: Tiếp, Kết thúc, Bắt đầu là nút chính (nền màu); Đáp án, Đặt lại, Chơi lại, Câu tiếp, Về bảng là nút phụ (nền trắng, viền màu); đều bo tròn dạng viên thuốc.
- Dòng nhắc "lưu .pptm và bật macro" chuyển vào phần Ghi chú của slide, học sinh không còn thấy.
- Sửa lỗi tạo trò Hái quả, Hộp quà bí mật (gắn liên kết vào nhóm hình) và Gắn nhãn hình (trình tự hiệu ứng).

## Phiên bản 1.2 (tháng 12/2026)

- Bộ nhân vật mới: các bạn học sinh mặc áo màu đội, 8 tư thế, cùng linh vật Cú Mèo, vẽ bằng hình khối PowerPoint (không cần file ảnh, đổi màu được).
- Kéo co: hai nhóm bạn kéo dây thay cho hai ô màu, cả nhóm nhích theo dây; đội thắng nhảy mừng, đội thua buồn.
- Đua về đích và Cờ ôn tập: quân cờ là bạn nhỏ. Bảng điểm: bạn cầm cờ đội. Leo núi: bạn leo lên đỉnh và giơ tay mừng. Trồng cây, Vòng quay, Bốc thăm: có bạn đứng cạnh.
- Thẻ Nhân vật trong Tùy chỉnh: bật hoặc tắt, số bạn mỗi đội, ngoại hình đa dạng hay giống nhau, nút chèn slide bảng mẫu nhân vật.
- Hộp Tùy chỉnh: thanh tiêu đề dùng chữ không dấu (trước bị lỗi phông); ô xem trước vẽ theo đúng kiểu trò đang chỉnh, lấy câu hỏi và tên đội thật trong bảng.
- Hiệu ứng động khi trình chiếu, không cần macro: nhún nhảy, vẫy tay, tay chân đánh nhịp khi chạy, cả đội giật dây khi kéo co, nhảy cẫng khi thắng, lắc đầu và rơi nước mắt khi thua, mắt lấp lánh, Cú Mèo vỗ cánh. Chọn mức Vui nhộn, Nhẹ (cho máy yếu) hoặc Tắt.

## Phiên bản 1.1 (tháng 12/2026)

- Nút **Tùy chỉnh** mới: hộp thoại 4 thẻ (Giao diện, Chữ, Luật chơi, Nhãn và ngôn ngữ) có ô xem trước, chọn bằng danh sách thả xuống thay cho gõ số.
- Phông chữ và cỡ chữ (Vừa, To, Rất to) cho mọi trò.
- Chữ trên slide bằng Tiếng Việt hoặc English: nút, lời khen, hướng dẫn, tên trò mặc định. Sửa riêng được 18 nhãn hay dùng.
- Lưu làm mặc định của tôi: các trò tạo sau dùng sẵn phông, cỡ chữ, ngôn ngữ, nhãn, luật chơi.
- Tùy chỉnh đi theo khi Đổi trò và khi lưu vào Thư viện.

## Phiên bản 1.0 (tháng 12/2026)

Bản phát hành đầu tiên cho giáo viên, miễn phí. Phát triển: Phạm Văn Tú.

**40 trò chơi** trong 7 nhóm trên Ribbon: Đố vui, Ô chữ, Ghép nối, Ngẫu nhiên, Thi đua, Mầm non, Tư duy. Mỗi trò ghi cấp học (MN, TH, TrH) và có cần macro hay không.

**Mới trong giai đoạn 3**

- 20 trò mới: Đố hình, Hai thật một giả, Leo thang câu hỏi, Mê cung kiến thức, Truy tìm kho báu, Giải mật thư, Tìm hình giống nhau, Ghép hình với bóng, Đếm và chọn số, Cái gì biến mất, Nhận biết chữ số màu, Nghe tiếng đoán vật, Tìm điểm khác nhau, Gắn nhãn hình, Kéo co kiến thức, Trồng cây và leo núi, Cờ ôn tập, Phòng thoát hiểm, Tìm từ trong bảng chữ, Công cụ lớp học.
- Giao diện theo cấp học: Mầm non (màu tươi, chữ to hơn), Tiểu học, Trung học (trầm, chữ Segoe UI). Trò mầm non và trung học được chọn sẵn giao diện phù hợp.
- Kéo thả mở rộng cho Sắp xếp thứ tự và Nối cặp (trước chỉ có Phân loại).
- Mục là hình ảnh và âm thanh: nút Chèn hình, mã `[Hình n]`, `[Bóng n]`, `[Âm thanh n]`; thư viện .tcl lưu kèm ảnh.
- Tùy chọn có danh sách nhập bằng số (ví dụ `2` = Kéo thả), tự kiểm tra khi bấm Tạo.
- Nút Hướng dẫn hiện số phiên bản.
- Ribbon: nhóm Thao tác đưa lên đầu, các nút Thư viện và Excel bấm trực tiếp, nút Tạo / Cập nhật có icon nổi bật.

**Yêu cầu:** PowerPoint 2010 trở lên trên Windows (32 hoặc 64 bit). Không chạy trên Mac, PowerPoint web, WPS.

**Đã biết:** chưa chạy thử đầy đủ trên mọi phiên bản Office; xem danh sách kiểm thử trong README. Trò có macro cần lưu .pptm và bật macro khi mở.
