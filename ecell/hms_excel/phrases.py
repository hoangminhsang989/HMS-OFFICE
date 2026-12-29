"""English texts of dialogs, menus and messages with their Vietnamese and Korean versions.

One text per line: ``English|Vietnamese|Korean``. ``{}`` stands for a changing part.
"""

from __future__ import annotations

TABLE = """
OK|OK|확인
&OK|OK|확인
Cancel|Hủy|취소
&Yes|&Có|예(&Y)
&No|&Không|아니요(&N)
Close|Đóng|닫기
Apply|Áp dụng|적용
Save|Lưu|저장
Discard|Không lưu|저장 안 함
Delete|Xóa|삭제
Remove|Bỏ|제거
Add|Thêm|추가
Add...|Thêm...|추가...
Edit...|Sửa...|편집...
New...|Mới...|새로 만들기...
Modify...|Sửa...|수정...
Create|Tạo|만들기
Import|Nhập|가져오기
Show|Hiện|표시
Reset|Đặt lại|다시 설정
Restart|Làm lại|다시 시작
Finish|Xong|마침
Browse...|Chọn tệp...|찾아보기...
Clear All|Xóa hết|모두 지우기
Select All|Chọn hết|모두 선택
Unselect All|Bỏ chọn hết|모두 선택 취소
Preview|Xem trước|미리 보기
Live Preview|Xem trước|실시간 미리 보기
Sample|Mẫu|보기
Lines & Rectangles|Đường kẻ và hình chữ nhật|선 및 사각형
Basic Shapes|Hình cơ bản|기본 도형
Block Arrows|Mũi tên khối|블록 화살표
Flowchart|Lưu đồ|순서도
Stars & Callouts|Ngôi sao và chú thích|별 및 설명선
Line Arrow|Đường có mũi tên|선 화살표
Line Arrow: Double|Đường hai mũi tên|선 화살표: 양방향
Connector: Elbow|Đường nối gấp khúc|연결선: 꺾임
Connector: Elbow Arrow|Đường nối gấp khúc có mũi tên|연결선: 꺾인 화살표
Connector: Elbow Double-Arrow|Đường nối gấp khúc hai mũi tên|연결선: 꺾인 양쪽 화살표
Connector: Curved|Đường nối cong|연결선: 구부러짐
Connector: Curved Arrow|Đường nối cong có mũi tên|연결선: 구부러진 화살표
Connector: Curved Double-Arrow|Đường nối cong hai mũi tên|연결선: 구부러진 양쪽 화살표
Rectangle|Hình chữ nhật|직사각형
Rounded Rectangle|Chữ nhật bo góc|둥근 모서리 직사각형
Rectangle: Single Corner Snipped|Chữ nhật cắt một góc|한쪽 모서리가 잘린 사각형
Rectangle: Top Corners Rounded|Chữ nhật bo hai góc trên|양쪽 위 모서리가 둥근 사각형
Text Box|Hộp chữ|텍스트 상자
Oval|Hình bầu dục|타원
Triangle|Tam giác|삼각형
Right Triangle|Tam giác vuông|직각 삼각형
Parallelogram|Hình bình hành|평행 사변형
Trapezoid|Hình thang|사다리꼴
Diamond|Hình thoi|다이아몬드
Arrow: Pentagon|Mũi tên ngũ giác|화살표: 오각형
Pentagon|Ngũ giác|오각형
Hexagon|Lục giác|육각형
Octagon|Bát giác|팔각형
Plus|Dấu cộng|더하기
Cylinder|Hình trụ|원통형
Cube|Hình khối hộp|정육면체
Frame|Khung|액자
Circle: Hollow|Vòng tròn rỗng|원형: 비어 있음
Not Allowed Symbol|Dấu cấm|금지 기호
Block Arc|Cung khối|막힌 원호
Arc|Cung tròn|원호
Heart|Trái tim|하트
Lightning Bolt|Tia sét|번개
Sun|Mặt trời|해
Moon|Mặt trăng|달
Cloud|Đám mây|구름
Smiley Face|Mặt cười|웃는 얼굴
Double Bracket|Cặp ngoặc vuông|양쪽 대괄호
Double Brace|Cặp ngoặc nhọn|양쪽 중괄호
Left Brace|Ngoặc nhọn trái|왼쪽 중괄호
Right Brace|Ngoặc nhọn phải|오른쪽 중괄호
Right Arrow|Mũi tên phải|오른쪽 화살표
Left Arrow|Mũi tên trái|왼쪽 화살표
Up Arrow|Mũi tên lên|위쪽 화살표
Down Arrow|Mũi tên xuống|아래쪽 화살표
Left-Right Arrow|Mũi tên trái phải|왼쪽/오른쪽 화살표
Up-Down Arrow|Mũi tên lên xuống|위쪽/아래쪽 화살표
Quad Arrow|Mũi tên bốn hướng|사방향 화살표
Left-Right-Up Arrow|Mũi tên ba hướng|왼쪽/오른쪽/위쪽 화살표
Left-Up Arrow|Mũi tên trái và lên|왼쪽/위쪽 화살표
Bent-Up Arrow|Mũi tên gập lên|위로 굽은 화살표
Striped Right Arrow|Mũi tên phải có sọc|줄무늬가 있는 오른쪽 화살표
Notched Right Arrow|Mũi tên phải có khía|갈매기형 오른쪽 화살표
Bent Arrow|Mũi tên gập|굽은 화살표
U-Turn Arrow|Mũi tên quay đầu|U자형 화살표
Chevron|Mũi tên chữ V|갈매기형 수장
Flowchart: Process|Lưu đồ: Xử lý|순서도: 처리
Flowchart: Decision|Lưu đồ: Quyết định|순서도: 판단
Flowchart: Data|Lưu đồ: Dữ liệu|순서도: 데이터
Flowchart: Document|Lưu đồ: Tài liệu|순서도: 문서
Flowchart: Terminator|Lưu đồ: Bắt đầu, kết thúc|순서도: 수행의 시작/종료
Flowchart: Connector|Lưu đồ: Điểm nối|순서도: 연결자
Flowchart: Magnetic Disk|Lưu đồ: Kho dữ liệu|순서도: 자기 디스크
4-Point Star|Sao 4 cánh|별: 꼭짓점 4개
5-Point Star|Sao 5 cánh|별: 꼭짓점 5개
6-Point Star|Sao 6 cánh|별: 꼭짓점 6개
8-Point Star|Sao 8 cánh|별: 꼭짓점 8개
Explosion|Hình nổ|폭발
Ribbon: Tilted Up|Ruy băng cong lên|리본: 위로 기울어짐
Ribbon: Tilted Down|Ruy băng cong xuống|리본: 아래로 기울어짐
Scroll: Vertical|Cuộn giấy dọc|두루마리: 세로
Scroll: Horizontal|Cuộn giấy ngang|두루마리: 가로
Wave|Lượn sóng|물결
Rectangular Callout|Chú thích chữ nhật|사각형 설명선
Rounded Rectangular Callout|Chú thích bo góc|둥근 사각형 설명선
Oval Callout|Chú thích bầu dục|타원형 설명선
Thought Bubble: Cloud|Bong bóng suy nghĩ|생각 풍선: 구름 모양
Callout: Line|Chú thích có đường chỉ|설명선: 선
Callout: Bent Line|Chú thích đường chỉ gập|설명선: 꺾인 선
Lock aspect ratio|Giữ tỉ lệ|가로 세로 비율 고정
Width:|Rộng:|너비:
Height:|Cao:|높이:
Settings|Thiết lập|설정
Details|Chi tiết|세부 정보
None|Không|없음
(None)|(Không)|(없음)
All|Tất cả|모두
Name|Tên|이름
Name:|Tên:|이름:
Comment|Ghi chú|설명
Comment:|Ghi chú:|설명:
Value|Giá trị|값
Values|Giá trị|값
Formula|Công thức|수식
Formulas|Công thức|수식
Formats|Định dạng|서식
Comments|Chú thích|메모
Comments and Notes|Chú thích và ghi chú|메모 및 노트
Column|Cột|열
Columns|Cột|열
Rows|Hàng|행
Row|Hàng|행
Cell|Ô|셀
Cell:|Ô:|셀:
Sheet|Trang tính|시트
Workbook|Sổ tính|통합 문서
Color|Màu|색
Color:|Màu:|색:
Colors|Màu|색
Colors:|Màu:|색:
Type|Loại|종류
Type:|Loại:|종류:
Title|Tiêu đề|제목
Title:|Tiêu đề:|제목:
Text|Văn bản|텍스트
Text:|Văn bản:|텍스트:
Top|Trên|위쪽
Bottom|Dưới|아래쪽
Left|Trái|왼쪽
Right|Phải|오른쪽
Center|Giữa|가운데
Horizontal|Ngang|가로
Vertical|Dọc|세로
Maximum:|Lớn nhất:|최대값:
Minimum:|Nhỏ nhất:|최소값:
Max|Lớn nhất|최대
Min|Nhỏ nhất|최소
Sum|Tổng|합계
Average|Trung bình|평균
Count|Đếm|개수
Count Numbers|Đếm số|숫자 개수
Product|Tích|곱
StdDev|Độ lệch chuẩn|표본 표준 편차
StdDevp|Độ lệch chuẩn tổng thể|표준 편차
Var|Phương sai|표본 분산
Varp|Phương sai tổng thể|분산
Trace Error|Dò lỗi|오류 추적
Ignore Error|Bỏ qua lỗi|오류 무시
Edit in Formula Bar|Sửa trong thanh công thức|수식 입력줄에서 편집
Insert...|Chèn...|삽입...
Delete...|Xóa...|삭제...
Insert Row(s)|Chèn hàng|행 삽입
Delete Row(s)|Xóa hàng|행 삭제
Insert Column(s)|Chèn cột|열 삽입
Delete Column(s)|Xóa cột|열 삭제
Clear Contents|Xóa nội dung|내용 지우기
Row Height...|Chiều cao hàng...|행 높이...
AutoFit Row Height|Tự chỉnh chiều cao hàng|행 높이 자동 맞춤
Column Width...|Độ rộng cột...|열 너비...
AutoFit Column Width|Tự chỉnh độ rộng cột|열 너비 자동 맞춤
Hide|Ẩn|숨기기
Unhide|Bỏ ẩn|숨기기 취소
Format Cells...|Định dạng ô...|셀 서식...
Cut|Cắt|잘라내기
Copy|Sao chép|복사
Paste|Dán|붙여넣기
Paste Special...|Dán đặc biệt...|선택하여 붙여넣기...
Sort A to Z|Sắp xếp A đến Z|오름차순 정렬
Sort Z to A|Sắp xếp Z đến A|내림차순 정렬
Filter|Lọc|필터
Clear Filter|Bỏ lọc|필터 지우기
Open Hyperlink|Mở liên kết|하이퍼링크 열기
Edit Hyperlink...|Sửa liên kết...|하이퍼링크 편집...
Remove Hyperlink|Bỏ liên kết|하이퍼링크 제거
Link...|Liên kết...|링크...
Edit Comment...|Sửa chú thích...|메모 편집...
Delete Comment|Xóa chú thích|메모 삭제
Insert Comment...|Chèn chú thích...|메모 삽입...
Time Level|Mức thời gian|시간 수준
Delete Timeline|Xóa đường thời gian|시간 표시 막대 삭제
Delete Slicer|Xóa bộ cắt|슬라이서 삭제
Edit Chart...|Sửa biểu đồ...|차트 편집...
Control Properties / Assign Macro...|Thuộc tính điều khiển / Gán macro...|컨트롤 속성 / 매크로 지정...
Format Object...|Định dạng đối tượng...|개체 서식...
Bring to Front|Đưa lên trên cùng|맨 앞으로 가져오기
Bring Forward|Đưa lên một lớp|앞으로 가져오기
Send Backward|Đưa xuống một lớp|뒤로 보내기
Send to Back|Đưa xuống dưới cùng|맨 뒤로 보내기
Move Left|Chuyển sang trái|왼쪽으로 이동
Move Right|Chuyển sang phải|오른쪽으로 이동
No visible cells were found.|Không tìm thấy ô nào đang hiện.|화면에 보이는 셀이 없습니다.
Selection is restricted on protected sheet.|Trang tính đang được bảo vệ, không chọn được ô này.|보호된 시트에서는 선택이 제한됩니다.
Fill selection exceeds 50,000-cell interactive limit|Vùng điền vượt quá 50.000 ô|채우기 범위가 50,000셀을 초과합니다
Selection is too large for Ctrl+Enter fill.|Vùng chọn quá lớn để điền bằng Ctrl+Enter.|Ctrl+Enter로 채우기에는 선택 범위가 너무 큽니다.
Selection is too large to move.|Vùng chọn quá lớn để di chuyển.|이동하기에는 선택 범위가 너무 큽니다.
Cannot change part of a merged cell.|Không thể thay đổi một phần của ô đã gộp.|병합된 셀의 일부를 변경할 수 없습니다.
Cannot move part of a merged cell.|Không thể di chuyển một phần của ô đã gộp.|병합된 셀의 일부를 이동할 수 없습니다.
You can't change part of an array.|Không thể thay đổi một phần của mảng.|배열의 일부를 변경할 수 없습니다.
Array formulas are not valid in merged cells.|Không dùng được công thức mảng trong ô đã gộp.|병합된 셀에는 배열 수식을 사용할 수 없습니다.
Multi-cell array formulas are not allowed in tables.|Không dùng được công thức mảng nhiều ô trong bảng.|표에서는 다중 셀 배열 수식을 사용할 수 없습니다.
The array formula covers too many cells.|Công thức mảng trải trên quá nhiều ô.|배열 수식의 셀이 너무 많습니다.
Double-click a PivotTable data cell to show details.|Bấm đúp vào ô dữ liệu của PivotTable để xem chi tiết.|피벗 테이블 데이터 셀을 두 번 클릭하면 세부 정보가 표시됩니다.
Hyperlink: {}|Liên kết: {}|하이퍼링크: {}
{} cells to {}|{} ô đến {}|셀 {}개 → {}
Target sheet '{}' is hidden.|Trang tính đích '{}' đang ẩn.|대상 시트 '{}'이(가) 숨겨져 있습니다.
Navigated to {}|Đã đến {}|{}(으)로 이동함
Invalid link target '{}': {}|Đích liên kết '{}' không hợp lệ: {}|잘못된 링크 대상 '{}': {}
(No named ranges or tables)|(Chưa có tên vùng hay bảng)|(이름이나 표 없음)
Cell Styles|Kiểu ô|셀 스타일
Go To Special|Đi tới đặc biệt|이동 옵션
Go To|Đi tới|이동
Select|Chọn|선택
Constants|Hằng số|상수
Blanks|Ô trống|빈 셀
Blanks:|Ô trống:|빈 셀:
Current region|Vùng hiện tại|현재 영역
Last cell|Ô cuối cùng|마지막 셀
Visible cells only|Chỉ các ô đang hiện|화면에 보이는 셀만
No cells were found.|Không tìm thấy ô nào.|해당하는 셀이 없습니다.
Selected {} cell(s).|Đã chọn {} ô.|셀 {}개를 선택했습니다.
Conditional formats|Định dạng có điều kiện|조건부 서식
Data validation|Kiểm tra dữ liệu|데이터 유효성
Errors|Lỗi|오류
Numbers|Số|숫자
Logicals|Lôgic|논리값
Sort A to Z / Smallest to Largest|Sắp xếp A đến Z / nhỏ đến lớn|오름차순 / 작은 값부터 정렬
Sort Z to A / Largest to Smallest|Sắp xếp Z đến A / lớn đến nhỏ|내림차순 / 큰 값부터 정렬
Clear Filter From Column|Bỏ lọc ở cột này|이 열의 필터 지우기
Filter mode:|Cách lọc:|필터 방식:
Values & Dates|Giá trị và ngày|값 및 날짜
Custom Criteria|Điều kiện tùy chỉnh|사용자 지정 조건
Top 10|10 mục đầu|상위 10
Search...|Tìm...|검색...
Criteria value...|Giá trị so sánh...|조건 값...
Percent of selected values|Phần trăm các giá trị|값의 백분율
Condition:|Điều kiện:|조건:
Show Top / Bottom AutoFilter:|Hiện các mục trên / dưới:|상위 / 하위 표시:
Filter by color:|Lọc theo màu:|색 기준 필터:
No fill or font colors|Không có màu nền hay màu chữ|채우기 또는 글꼴 색 없음
Equals|Bằng|같음
Does Not Equal|Khác|같지 않음
Contains|Có chứa|포함
Does Not Contain|Không chứa|포함하지 않음
Begins With|Bắt đầu bằng|시작 문자
Ends With|Kết thúc bằng|끝 문자
Greater Than|Lớn hơn|보다 큼
Greater Than Or Equal|Lớn hơn hoặc bằng|크거나 같음
Less Than|Nhỏ hơn|보다 작음
Less Than Or Equal|Nhỏ hơn hoặc bằng|작거나 같음
And|Và|그리고
Or|Hoặc|또는
Fill #{}|Nền #{}|채우기 #{}
Font #{}|Chữ #{}|글꼴 #{}
Author|Tác giả|작성자
Author:|Tác giả:|작성자:
Threaded Comments|Chú thích trao đổi|스레드 메모
Write comment or @mention reply...|Viết chú thích hoặc trả lời...|메모 또는 회신 입력...
New Thread|Trao đổi mới|새 스레드
Reply|Trả lời|회신
Resolve / Reopen|Đã xong / Mở lại|해결 / 다시 열기
Select a comment thread to reply to.|Hãy chọn trao đổi để trả lời.|회신할 스레드를 선택하세요.
Comment Error|Lỗi chú thích|메모 오류
Conditional Formatting Rules Manager|Quản lý quy tắc định dạng có điều kiện|조건부 서식 규칙 관리자
Move Up|Lên|위로 이동
Move Down|Xuống|아래로 이동
Edit Selected Rule|Sửa quy tắc đã chọn|선택한 규칙 편집
Delete Rule|Xóa quy tắc|규칙 삭제
Clear Selection Rules|Xóa quy tắc ở vùng chọn|선택 영역 규칙 지우기
Rule Type|Loại quy tắc|규칙 유형
Rule Type:|Loại quy tắc:|규칙 유형:
Applies to|Áp dụng cho|적용 대상
Applies to:|Áp dụng cho:|적용 대상:
Stop If True|Dừng nếu đúng|True일 경우 중지
New Rule|Quy tắc mới|새 규칙
Edit Rule #{}|Sửa quy tắc số {}|규칙 편집 #{}
Operator / Subtype:|Phép so sánh:|연산자 / 하위 유형:
Formula1 / Value|Công thức 1 / giá trị|수식1 / 값
Formula2 (Between)|Công thức 2 (nằm giữa)|수식2 (범위)
Values / Formula:|Giá trị / công thức:|값 / 수식:
Add Rule|Thêm quy tắc|규칙 추가
Save Rule|Lưu quy tắc|규칙 저장
Cancel Edit|Thôi sửa|편집 취소
Format / Apply:|Định dạng / áp dụng:|서식 / 적용:
Rank must be a positive integer|Thứ hạng phải là số nguyên dương|순위는 양의 정수여야 합니다
Cell Value|Giá trị ô|셀 값
Use a Formula|Dùng công thức|수식 사용
Text Contains|Văn bản có chứa|텍스트 포함
Blanks / Errors|Ô trống / lỗi|빈 셀 / 오류
Date Occurring|Ngày xảy ra|발생 날짜
Top / Bottom Rank|Thứ hạng trên / dưới|상위 / 하위 순위
Above / Below Average|Trên / dưới trung bình|평균 초과 / 미만
Unique / Duplicate|Duy nhất / trùng lặp|고유 / 중복
Data Bar|Thanh dữ liệu|데이터 막대
Color Scale|Thang màu|색조
Icon Set|Bộ biểu tượng|아이콘 집합
Between|Nằm giữa|사이에 있음
Not Between|Không nằm giữa|사이에 없음
Equal To|Bằng|같음
Not Equal To|Khác|같지 않음
Edit Chart|Sửa biểu đồ|차트 편집
Insert / Configure Chart|Chèn / thiết lập biểu đồ|차트 삽입 / 구성
Chart Type:|Loại biểu đồ:|차트 종류:
Chart Title|Tiêu đề biểu đồ|차트 제목
Series In:|Chuỗi theo:|계열 방향:
Legend:|Chú giải:|범례:
Gaps (Not Plotted)|Để hở (không vẽ)|간격 (표시 안 함)
Zero|Bằng 0|0
Connect (Interpolated)|Nối liền|선으로 연결
Primary Y Title|Tiêu đề trục Y chính|기본 Y축 제목
2nd Y Title (e.g. Margin %)|Tiêu đề trục Y phụ (ví dụ Biên %)|보조 Y축 제목
Y Axes / 2nd Fmt:|Trục Y / dạng số trục phụ:|Y축 / 보조 서식:
Plot Visible Cells Only|Chỉ vẽ các ô đang hiện|보이는 셀만 표시
(Worksheet Range)|(Vùng trang tính)|(워크시트 범위)
Pivot Source:|Nguồn Pivot:|피벗 원본:
Series & Combo / Trendlines|Chuỗi, kết hợp và đường xu hướng|계열, 콤보 및 추세선
(Inherit Chart Type)|(Theo loại biểu đồ)|(차트 종류 상속)
Series Override:|Loại riêng của chuỗi:|계열별 종류:
Primary Axis|Trục chính|기본 축
Secondary Y Axis|Trục Y phụ|보조 Y축
Axis Group:|Nhóm trục:|축 그룹:
Trendline:|Đường xu hướng:|추세선:
Poly/MA Order:|Bậc / chu kỳ:|차수 / 구간:
Equation|Phương trình|수식 표시
Percent|Phần trăm|백분율
Series|Chuỗi|계열
Category|Danh mục|항목
Data Labels:|Nhãn dữ liệu:|데이터 레이블:
Both|Cả hai|양쪽
Plus (+)|Cộng (+)|플러스 (+)
Minus (-)|Trừ (-)|마이너스 (-)
Error Bars:|Thanh sai số:|오차 막대:
Series Color|Màu chuỗi|계열 색
Series Color...|Màu chuỗi...|계열 색...
Chart Error|Lỗi biểu đồ|차트 오류
Create Table|Tạo bảng|표 만들기
Where is the data for your table?|Dữ liệu của bảng nằm ở đâu?|표에 사용할 데이터는 어디에 있습니까?
Auto (e.g. Table1)|Tự đặt (ví dụ Table1)|자동 (예: Table1)
Table name (optional):|Tên bảng (không bắt buộc):|표 이름 (선택):
My table has headers|Bảng có hàng tiêu đề|머리글 포함
Tip: Press Ctrl+T to quickly format a data region as a structured Table.|Mẹo: bấm Ctrl+T để biến vùng dữ liệu thành bảng.|팁: Ctrl+T를 누르면 데이터 영역을 표로 만들 수 있습니다.
Import CSV / TSV Data|Nhập dữ liệu CSV / TSV|CSV / TSV 데이터 가져오기
Import CSV / TSV File|Nhập tệp CSV / TSV|CSV / TSV 파일 가져오기
Path to .csv or .tsv file|Đường dẫn tệp .csv hoặc .tsv|.csv 또는 .tsv 파일 경로
File Origin (Encoding):|Bảng mã của tệp:|파일 인코딩:
Char|Ký tự|문자
Delimiter:|Dấu phân cách:|구분 기호:
Select CSV / TSV File|Chọn tệp CSV / TSV|CSV / TSV 파일 선택
File:|Tệp:|파일:
Select a CSV or TSV file to preview.|Chọn tệp CSV hoặc TSV để xem trước.|미리 볼 CSV 또는 TSV 파일을 선택하세요.
No file selected to import.|Chưa chọn tệp để nhập.|가져올 파일을 선택하지 않았습니다.
Unable to read file: {}|Không đọc được tệp: {}|파일을 읽을 수 없습니다: {}
File not found: {}|Không tìm thấy tệp: {}|파일을 찾을 수 없습니다: {}
Sort|Sắp xếp|정렬
Add Level|Thêm mức|기준 추가
Delete Level|Xóa mức|기준 삭제
Case sensitive|Phân biệt chữ hoa, chữ thường|대/소문자 구분
Sort On|Sắp theo|정렬 기준
Order|Thứ tự|순서
Sort Color|Màu sắp xếp|정렬 색
A to Z / Ascending|A đến Z / tăng dần|오름차순
Z to A / Descending|Z đến A / giảm dần|내림차순
No Fill|Không màu nền|채우기 없음
Automatic Font|Màu chữ tự động|자동 글꼴 색
Cell Values|Giá trị ô|셀 값
Cell Color|Màu ô|셀 색
Font Color|Màu chữ|글꼴 색
Name Manager|Quản lý tên|이름 관리자
Refers To|Tham chiếu tới|참조 대상
Refers to:|Tham chiếu tới:|참조 대상:
Refers to cells|Các ô tham chiếu|참조 셀
Refers to cells:|Các ô tham chiếu:|참조 셀:
Scope|Phạm vi|범위
Scope:|Phạm vi:|범위:
Optional note|Ghi chú (không bắt buộc)|설명 (선택)
Remove Duplicates|Xóa dòng trùng|중복된 항목 제거
My data has headers|Dữ liệu có hàng tiêu đề|내 데이터에 머리글 표시
Select at least one column.|Hãy chọn ít nhất một cột.|열을 하나 이상 선택하세요.
Goal Seek|Tìm mục tiêu|목표값 찾기
Set cell:|Đặt ô:|수식 셀:
To value:|Thành giá trị:|찾는 값:
By changing cell:|Bằng cách đổi ô:|값을 바꿀 셀:
Subtotal|Tổng phụ|부분합
At each change in:|Mỗi khi thay đổi ở:|그룹화할 항목:
Use function:|Dùng hàm:|사용할 함수:
Add subtotal to:|Thêm tổng phụ vào:|부분합 계산 항목:
Replace current subtotals|Thay các tổng phụ hiện có|새로운 값으로 대치
Summary below data|Tổng nằm dưới dữ liệu|데이터 아래에 요약 표시
Select at least one subtotal column.|Hãy chọn ít nhất một cột tính tổng phụ.|부분합 열을 하나 이상 선택하세요.
Data Table|Bảng dữ liệu|데이터 표
Table range:|Vùng bảng:|표 범위:
Row input cell:|Ô nhập theo hàng:|행 입력 셀:
Column input cell:|Ô nhập theo cột:|열 입력 셀:
Edit Scenario|Sửa kịch bản|시나리오 편집
Add Scenario|Thêm kịch bản|시나리오 추가
Scenario name:|Tên kịch bản:|시나리오 이름:
Changing cells:|Các ô thay đổi:|변경 셀:
Values (comma-sep):|Giá trị (cách nhau bằng dấu phẩy):|값 (쉼표로 구분):
Scenario Manager|Quản lý kịch bản|시나리오 관리자
Scenarios:|Các kịch bản:|시나리오:
Summary...|Tóm tắt...|요약...
Result cells:|Ô kết quả:|결과 셀:
Scenario name cannot be empty|Chưa nhập tên kịch bản|시나리오 이름을 입력하세요
Consolidate|Hợp nhất dữ liệu|통합
Function:|Hàm:|함수:
Reference:|Tham chiếu:|참조:
Destination:|Nơi đặt:|대상:
Top row|Hàng trên cùng|첫 행
Left column|Cột bên trái|왼쪽 열
Create links to source data|Tạo liên kết tới dữ liệu nguồn|원본 데이터에 연결
Add at least one source reference|Hãy thêm ít nhất một vùng nguồn|원본 참조를 하나 이상 추가하세요
Create Forecast Worksheet|Tạo trang dự báo|예측 워크시트 만들기
Include Line Chart|Kèm biểu đồ đường|꺾은선형 차트 포함
Timeline Range:|Vùng thời gian:|시간 표시 범위:
Values Range:|Vùng giá trị:|값 범위:
Forecast End:|Dự báo đến:|예측 종료:
Confidence Interval:|Khoảng tin cậy:|신뢰 구간:
Seasonality (1=Auto):|Chu kỳ mùa (1 = tự động):|계절성 (1=자동):
Edit Links|Sửa liên kết|연결 편집
External Workbook Links:|Liên kết tới sổ tính khác:|외부 통합 문서 연결:
Update Values|Cập nhật giá trị|값 업데이트
Change Source...|Đổi nguồn...|원본 변경...
Break Link|Ngắt liên kết|연결 끊기
Source path:|Đường dẫn nguồn:|원본 경로:
Series in|Chuỗi theo|계열 방향
Linear|Cộng dần|선형
Growth|Nhân dần|급수
AutoFill|Tự điền|자동 채우기
(optional stop limit)|(giới hạn, không bắt buộc)|(선택: 종료값)
Step value:|Bước:|단계 값:
Stop value:|Giá trị cuối:|종료 값:
Fill Series|Điền chuỗi|연속 데이터 채우기
Selection exceeds 50,000-cell limit.|Vùng chọn vượt quá 50.000 ô.|선택 범위가 50,000셀을 초과합니다.
Step value must be numeric.|Bước phải là số.|단계 값은 숫자여야 합니다.
Stop value must be numeric.|Giá trị cuối phải là số.|종료 값은 숫자여야 합니다.
Data Validation|Kiểm tra dữ liệu|데이터 유효성
Allow:|Cho phép:|제한 대상:
Data:|Dữ liệu:|제한 방법:
Minimum / Source / Formula:|Nhỏ nhất / nguồn / công thức:|최소값 / 원본 / 수식:
Ignore blank|Bỏ qua ô trống|공백 무시
In-cell dropdown|Danh sách thả xuống trong ô|드롭다운 표시
Show input message when cell is selected|Hiện lời nhắc khi chọn ô|셀을 선택하면 설명 메시지 표시
Input message:|Lời nhắc:|설명 메시지:
Input Message|Lời nhắc nhập|설명 메시지
Show error alert after invalid data is entered|Báo lỗi khi nhập dữ liệu sai|잘못된 데이터를 입력하면 오류 메시지 표시
Stop|Chặn|중지
Warning|Cảnh báo|경고
Information|Thông tin|정보
Style:|Kiểu:|스타일:
Error message:|Lời báo lỗi:|오류 메시지:
Error Alert|Báo lỗi|오류 메시지
Any value|Mọi giá trị|모든 값
Whole number|Số nguyên|정수
Decimal|Số thập phân|소수점
List|Danh sách|목록
Date|Ngày|날짜
Time|Giờ|시간
Text length|Độ dài văn bản|텍스트 길이
Custom|Tùy chỉnh|사용자 지정
Edit Cell Comment|Sửa chú thích ô|셀 메모 편집
New Cell Comment|Chú thích ô mới|새 셀 메모
Format Shape / Text Box|Định dạng hình / hộp chữ|도형 / 텍스트 상자 서식
Shape Preset:|Dạng hình:|도형 종류:
Fill Color...|Màu nền...|채우기 색...
Border Color...|Màu viền...|테두리 색...
Line Width (pt):|Độ dày nét (pt):|선 두께 (pt):
Rotation (deg):|Góc xoay (độ):|회전 (도):
Evaluate Formula|Tính từng bước công thức|수식 계산
Evaluate|Tính|계산
Step In|Bước vào|들어가기
Step Out|Bước ra|나가기
Reference: {}|Tham chiếu: {}|참조: {}
Step {} of {}|Bước {} / {}|{} / {}단계
Next evaluation: {} -> {}|Bước tính tới: {} -> {}|다음 계산: {} -> {}
Final result: {}|Kết quả: {}|최종 결과: {}
Formula is hidden on protected sheet.|Công thức bị ẩn vì trang tính được bảo vệ.|보호된 시트에서 수식이 숨겨져 있습니다.
Selected cell does not contain a formula.|Ô đang chọn không có công thức.|선택한 셀에 수식이 없습니다.
Find and Replace|Tìm và thay thế|찾기 및 바꾸기
Find|Tìm|찾기
Replace|Thay thế|바꾸기
Text or wildcard (*, ?, ~*, ~?, ~~)|Chữ hoặc ký tự đại diện (*, ?, ~*, ~?, ~~)|텍스트 또는 와일드카드 (*, ?, ~*, ~?, ~~)
Find what:|Tìm gì:|찾을 내용:
Replace with:|Thay bằng:|바꿀 내용:
Replacement text|Chữ thay thế|바꿀 텍스트
By Rows|Theo hàng|행
By Columns|Theo cột|열
Match case|Phân biệt chữ hoa, chữ thường|대/소문자 구분
Match entire cell contents|Khớp toàn bộ nội dung ô|전체 셀 내용 일치
Replace All|Thay hết|모두 바꾸기
Find All|Tìm hết|모두 찾기
Find Next|Tìm tiếp|다음 찾기
Within:|Trong:|범위:
Search:|Hướng tìm:|검색:
Look in:|Tìm ở:|찾는 위치:
Replacing in cell comments is not supported.|Chưa thay thế được trong chú thích.|메모에서는 바꾸기를 할 수 없습니다.
Enter text to find.|Hãy nhập chữ cần tìm.|찾을 텍스트를 입력하세요.
No matching cells found.|Không tìm thấy ô nào khớp.|일치하는 셀이 없습니다.
No matching cells replaced.|Không có ô nào được thay.|바꾼 셀이 없습니다.
Replaced 1 cell.|Đã thay 1 ô.|셀 1개를 바꿨습니다.
Found at {}!{}.|Tìm thấy ở {}!{}.|{}!{}에서 찾았습니다.
{} cell(s) found.|Tìm thấy {} ô.|셀 {}개를 찾았습니다.
Moved to {}!{}.|Đã đến {}!{}.|{}!{}(으)로 이동했습니다.
Made {} replacement(s).|Đã thay {} chỗ.|{}개를 바꿨습니다.
Fill Effects|Hiệu ứng nền|채우기 효과
Fill Effects...|Hiệu ứng nền...|채우기 효과...
Color 1:|Màu 1:|색 1:
Color 2:|Màu 2:|색 2:
Shading styles|Kiểu chuyển màu|음영 스타일
Diagonal up|Chéo lên|대각선 위로
Diagonal down|Chéo xuống|대각선 아래로
From center|Từ giữa ra|가운데에서
Format Cells|Định dạng ô|셀 서식
Category:|Loại:|범주:
General|Chung|일반
Number|Số|숫자
Currency|Tiền tệ|통화
Accounting|Kế toán|회계
Percentage|Phần trăm|백분율
Fraction|Phân số|분수
Scientific|Khoa học|지수
Decimal places:|Số chữ số thập phân:|소수 자릿수:
Use 1000 Separator (,)|Dùng dấu phân cách hàng nghìn (,)|1000 단위 구분 기호(,) 사용
Symbol:|Ký hiệu:|기호:
Negative numbers:|Số âm:|음수:
-1,234.10 (Red)|-1,234.10 (đỏ)|-1,234.10 (빨강)
(1,234.10) (Red)|(1,234.10) (đỏ)|(1,234.10) (빨강)
Format code:|Mã định dạng:|서식 코드:
Alignment|Căn chỉnh|맞춤
Text alignment|Căn chữ|텍스트 맞춤
Horizontal:|Ngang:|가로:
Vertical:|Dọc:|세로:
Indent:|Thụt lề:|들여쓰기:
Text control|Điều chỉnh chữ|텍스트 조정
Wrap text|Tự xuống dòng|자동 줄 바꿈
Shrink to fit|Thu nhỏ cho vừa ô|셀에 맞춤
Merge cells|Gộp ô|셀 병합
Justify|Căn đều|양쪽 맞춤
Center Across Selection|Giữa vùng chọn|선택 영역의 가운데로
Distributed|Phân bố đều|균등 분할
Orientation|Hướng chữ|방향
Degrees (-90 to 90):|Độ (-90 đến 90):|도 (-90 ~ 90):
Vertical stacked text (255°)|Chữ xếp dọc|세로 쓰기
Font|Phông chữ|글꼴
Font:|Phông chữ:|글꼴:
Size:|Cỡ:|크기:
Bold|Đậm|굵게
Italic|Nghiêng|기울임꼴
Underline:|Gạch chân:|밑줄:
Single|Một nét|실선
Double|Hai nét|이중 실선
Single Accounting|Một nét kế toán|실선(회계용)
Double Accounting|Hai nét kế toán|이중 실선(회계용)
Automatic|Tự động|자동
Effects|Hiệu ứng|효과
Strikethrough|Gạch ngang|취소선
Superscript|Chỉ số trên|위 첨자
Subscript|Chỉ số dưới|아래 첨자
Border|Viền|테두리
Border Edges|Các cạnh viền|테두리 선
Presets|Mẫu có sẵn|미리 설정
Outline|Viền ngoài|윤곽선
Inside|Viền trong|안쪽
Inside H|Ngang|안쪽 가로
Inside V|Dọc|안쪽 세로
Diag \\\\|Chéo \\\\|대각선 \\\\
Diag /|Chéo /|대각선 /
Weight:|Độ dày:|두께:
Continuous|Nét liền|실선
Dash|Nét gạch|파선
Dot|Nét chấm|점선
Dash Dot|Gạch chấm|일점쇄선
Dash Dot Dot|Gạch chấm chấm|이점쇄선
Slant Dash Dot|Gạch chấm xiên|기운 일점쇄선
Hairline|Rất mảnh|아주 가늘게
Thin|Mảnh|가늘게
Medium|Vừa|중간
Thick|Dày|굵게
Color: #000000|Màu: #000000|색: #000000
Color: {}|Màu: {}|색: {}
Fill|Nền|채우기
No Color|Không màu|색 없음
More Colors...|Thêm màu...|다른 색...
Background Color|Màu nền|배경색
Pattern Style:|Kiểu hoa văn:|무늬 스타일:
Pattern Background:|Màu nền hoa văn:|무늬 배경:
Gradient Shading:|Hướng chuyển màu:|그라데이션:
Solid|Đặc|단색
Linear Gradient|Chuyển màu thẳng|선형 그라데이션
From Center Gradient|Chuyển màu từ giữa|가운데 그라데이션
Horizontal Stripe|Sọc ngang|가로 줄무늬
Vertical Stripe|Sọc dọc|세로 줄무늬
Diagonal Stripe|Sọc chéo|대각선 줄무늬
Reverse Diagonal|Sọc chéo ngược|역대각선 줄무늬
Diagonal Crosshatch|Ô chéo|대각선 격자
Grid|Ô lưới|격자
Protection|Bảo vệ|보호
Locked|Khóa|잠금
Hidden|Ẩn công thức|숨김
Locking cells or hiding formulas has no effect until you protect the worksheet (Review tab, Protect group, Protect Sheet button).|Khóa ô hay ẩn công thức chỉ có tác dụng sau khi bảo vệ trang tính (thẻ Xem lại, nút Bảo vệ trang tính).|워크시트를 보호하기 전에는 셀 잠금 또는 수식 숨기기 효과가 없습니다(검토 탭, 시트 보호).
Insert Hyperlink|Chèn liên kết|하이퍼링크 삽입
Edit Hyperlink|Sửa liên kết|하이퍼링크 편집
Text to display in cell|Chữ hiện trong ô|셀에 표시할 텍스트
Text to display:|Chữ hiển thị:|표시할 텍스트:
Optional hover ScreenTip|Lời nhắc khi rê chuột (không bắt buộc)|화면 설명 (선택)
ScreenTip:|Lời nhắc:|화면 설명:
Existing File or Web Page|Tệp hoặc trang web|기존 파일/웹 페이지
Place in This Document|Vị trí trong tài liệu này|현재 문서
https://example.com or C:\\\\path\\\\file.xlsx|https://example.com hoặc C:\\\\thu-muc\\\\tep.xlsx|https://example.com 또는 C:\\\\path\\\\file.xlsx
Type the cell reference:|Nhập địa chỉ ô:|참조할 셀 입력:
Remove Link|Bỏ liên kết|링크 제거
Address (URL or file path):|Địa chỉ (trang web hoặc tệp):|주소 (URL 또는 파일 경로):
Or select a place in this document:|Hoặc chọn một vị trí trong tài liệu:|또는 이 문서에서 위치 선택:
Enter a target URL or internal document reference.|Hãy nhập địa chỉ hoặc vị trí trong tài liệu.|대상 URL 또는 문서 내 참조를 입력하세요.
Target cell: {}!{}|Ô đích: {}!{}|대상 셀: {}!{}
Insert Function|Chèn hàm|함수 삽입
Search by function name or parameter (e.g. SUM, VLOOKUP, rate)|Tìm theo tên hàm (ví dụ SUM, VLOOKUP)|함수 이름으로 검색 (예: SUM, VLOOKUP)
Search for a function:|Tìm hàm:|함수 검색:
All Categories|Tất cả|모두
Most Recently Used|Mới dùng gần đây|최근에 사용한 함수
Or select a category:|Hoặc chọn nhóm:|또는 범주 선택:
Select a function:|Chọn hàm:|함수 선택:
Formula: =|Công thức: =|수식: =
Formula: {}|Công thức: {}|수식: {}
No matching worksheet function|Không có hàm nào khớp|일치하는 함수가 없습니다
Paste Special|Dán đặc biệt|선택하여 붙여넣기
Operation|Phép tính|연산
Subtract|Trừ|빼기
Multiply|Nhân|곱하기
Divide|Chia|나누기
Skip blanks|Bỏ qua ô trống|내용 있는 셀만 붙여넣기
Transpose|Đổi hàng thành cột|행/열 바꿈
All except borders|Tất cả trừ viền|테두리만 제외
Column widths|Độ rộng cột|열 너비
Formulas and number formats|Công thức và dạng số|수식 및 숫자 서식
Values and number formats|Giá trị và dạng số|값 및 숫자 서식
Validation|Kiểm tra dữ liệu|유효성 검사
PivotTable Fields & Builder|Các trường và thiết lập PivotTable|피벗 테이블 필드 및 작성기
Insert Slicer for Selected Field|Chèn bộ cắt cho trường đã chọn|선택한 필드의 슬라이서 삽입
Insert Timeline for Selected Date Field|Chèn đường thời gian cho trường ngày đã chọn|선택한 날짜 필드의 시간 표시 막대 삽입
Value Field Settings & Totals|Thiết lập trường giá trị và tổng|값 필드 설정 및 총합계
Source Mode:|Kiểu nguồn:|원본 방식:
Source Range / Table:|Vùng / bảng nguồn:|원본 범위 / 표:
Summarize By:|Tính theo:|요약 기준:
Show Values As:|Hiện giá trị theo:|값 표시 형식:
Base Field:|Trường gốc:|기준 필드:
Row Grand Totals|Tổng cuối hàng|행 총합계
Column Grand Totals|Tổng cuối cột|열 총합계
Grand Totals:|Tổng cộng:|총합계:
Tabular Form|Dạng bảng|테이블 형식
Outline Form|Dạng phân cấp|개요 형식
Compact Form|Dạng gọn|압축 형식
Repeat All Labels|Lặp lại nhãn|모든 레이블 반복
Blank Rows|Hàng trống|빈 행
Report Layout:|Bố cục báo cáo:|보고서 레이아웃:
Clear Filters|Bỏ lọc|필터 지우기
Available Fields:|Các trường có sẵn:|사용 가능한 필드:
Apply / Update PivotTable|Áp dụng / cập nhật PivotTable|피벗 테이블 적용 / 업데이트
PivotTable Error|Lỗi PivotTable|피벗 테이블 오류
Document Inspector|Kiểm tra tài liệu|문서 검사
Remove Selected|Bỏ mục đã chọn|선택 항목 제거
Inspection Findings|Kết quả kiểm tra|검사 결과
Re-Inspect|Kiểm tra lại|다시 검사
OOXML Digital Signatures|Chữ ký số|디지털 서명
Sign Workbook...|Ký sổ tính...|통합 문서 서명...
Verify Signatures|Kiểm tra chữ ký|서명 확인
Remove Signatures|Bỏ chữ ký|서명 제거
Accessibility Checker|Kiểm tra trợ năng|접근성 검사
Save Required|Cần lưu trước|저장 필요
Workbook Signed|Đã ký sổ tính|통합 문서 서명됨
No accessibility issues found.|Không có vấn đề trợ năng nào.|접근성 문제가 없습니다.
Fit Page|Vừa trang|페이지 맞춤
Fit Width|Vừa bề ngang|너비 맞춤
Password|Mật khẩu|암호
Password:|Mật khẩu:|암호:
Protect Sheet - {}|Bảo vệ trang tính - {}|시트 보호 - {}
Protect worksheet and contents of locked cells|Bảo vệ trang tính và nội dung các ô đã khóa|잠긴 셀의 내용과 워크시트 보호
Password to unprotect sheet:|Mật khẩu để bỏ bảo vệ:|시트 보호 해제 암호:
Confirm password:|Nhập lại mật khẩu:|암호 확인:
Protect objects (shapes & charts)|Bảo vệ đối tượng (hình và biểu đồ)|개체 보호 (도형 및 차트)
Protect scenarios|Bảo vệ kịch bản|시나리오 보호
Protect Structure and Windows|Bảo vệ cấu trúc và cửa sổ|구조 및 창 보호
Protect workbook for:|Bảo vệ sổ tính về:|보호할 대상:
Structure|Cấu trúc|구조
Windows|Cửa sổ|창
Password (optional):|Mật khẩu (không bắt buộc):|암호 (선택):
Encrypt Document|Đặt mật khẩu mở tệp|문서 암호화
Encrypt the contents of this workbook using AES-256 (MS-OFFCRYPTO Agile). Leave empty to remove encryption.|Mã hóa nội dung sổ tính bằng AES-256. Để trống để bỏ mật khẩu.|이 통합 문서를 AES-256으로 암호화합니다. 비워 두면 암호화가 제거됩니다.
Reenter password:|Nhập lại mật khẩu:|암호 다시 입력:
Allow Edit Range|Vùng cho phép sửa|편집 허용 범위
Allow Users to Edit Ranges - {}|Các vùng cho phép sửa - {}|범위 편집 허용 - {}
Optional|Không bắt buộc|선택 사항
Range password:|Mật khẩu của vùng:|범위 암호:
Allow all users of this worksheet to:|Cho phép mọi người dùng trang tính này:|이 워크시트의 모든 사용자에게 허용:
Ranges unlocked by a password when sheet is protected:|Các vùng mở bằng mật khẩu khi trang tính được bảo vệ:|시트가 보호될 때 암호로 잠금 해제되는 범위:
Invalid Range|Vùng không hợp lệ|잘못된 범위
Select locked cells|Chọn ô đã khóa|잠긴 셀 선택
Select unlocked cells|Chọn ô không khóa|잠기지 않은 셀 선택
Format cells|Định dạng ô|셀 서식
Format columns|Định dạng cột|열 서식
Format rows|Định dạng hàng|행 서식
Insert columns|Chèn cột|열 삽입
Insert rows|Chèn hàng|행 삽입
Insert hyperlinks|Chèn liên kết|하이퍼링크 삽입
Delete columns|Xóa cột|열 삭제
Delete rows|Xóa hàng|행 삭제
Use AutoFilter|Dùng bộ lọc|자동 필터 사용
Use PivotTable and PivotChart|Dùng PivotTable và PivotChart|피벗 테이블 및 피벗 차트 사용
Solver Parameters|Thiết lập Solver|해 찾기 매개 변수
Set Objective:|Ô mục tiêu:|목표 설정:
Value Of:|Giá trị bằng:|지정값:
To:|Thành:|대상:
By Changing Variable Cells:|Bằng cách đổi các ô:|변수 셀 변경:
Subject to the Constraints:|Theo các điều kiện:|제한 조건에 종속:
Make Unconstrained Variables Non-Negative|Biến không có điều kiện phải không âm|제한되지 않은 변수를 음이 아닌 수로 설정
Select a Solving Method:|Cách giải:|해법 선택:
Generate Answer Report worksheet|Tạo trang báo cáo kết quả|해답 보고서 워크시트 만들기
Solve|Giải|해 찾기
Solver error: {}|Lỗi Solver: {}|해 찾기 오류: {}
Edit Sparklines|Sửa biểu đồ trong ô|스파크라인 편집
Create Sparklines|Tạo biểu đồ trong ô|스파크라인 만들기
Data Range:|Vùng dữ liệu:|데이터 범위:
Location Range:|Vùng đặt:|위치 범위:
Sparkline Type:|Loại:|스파크라인 종류:
Gaps|Để hở|간격
Connect data points (Span)|Nối các điểm|데이터 요소 연결
Empty Cells As:|Ô trống:|빈 셀 표시:
Line Weight (pt):|Độ dày nét (pt):|선 두께 (pt):
Vertical Axis Scaling|Thang trục đứng|세로 축 배율
Custom Min:|Nhỏ nhất:|최소값:
Custom Max:|Lớn nhất:|최대값:
Show Points & Options|Điểm và lựa chọn|요소 및 옵션 표시
High Point|Điểm cao nhất|높은 점
Low Point|Điểm thấp nhất|낮은 점
Negative Points|Điểm âm|음수 점
Markers|Điểm đánh dấu|표식
First Point|Điểm đầu|첫 점
Last Point|Điểm cuối|마지막 점
Show X Axis|Hiện trục X|X축 표시
Show Hidden Cells|Hiện cả ô đang ẩn|숨겨진 셀 표시
Automatic for Each Sparkline|Tự động cho từng biểu đồ|각 스파크라인에 자동
Same for All Sparklines (Group)|Chung cho cả nhóm|모든 스파크라인에 동일
Custom Value|Giá trị tùy chọn|사용자 지정 값
Convert Text to Columns|Tách chữ thành cột|텍스트 나누기
Original Data Type|Kiểu dữ liệu gốc|원본 데이터 형식
Delimited|Có dấu phân cách|구분 기호로 분리됨
Fixed width|Độ rộng cố định|너비가 일정함
Data Preview|Xem trước dữ liệu|데이터 미리 보기
Delimiters & Text Qualifier|Dấu phân cách và dấu bao chữ|구분 기호 및 텍스트 한정자
Tab|Tab|탭
Semicolon|Chấm phẩy|세미콜론
Comma|Phẩy|쉼표
Space|Dấu cách|공백
Other:|Khác:|기타:
Treat consecutive delimiters as one|Coi các dấu liền nhau là một|연속된 구분 기호를 하나로 처리
{none}|{không}|{없음}
Text qualifier:|Dấu bao chữ:|텍스트 한정자:
Fixed Width Column Breaks|Vị trí ngắt cột|고정 너비 열 구분
Break positions:|Vị trí ngắt:|구분 위치:
Source range: {}|Vùng nguồn: {}|원본 범위: {}
HMS-ECELL can convert only one column at a time.|Mỗi lần chỉ tách được một cột.|한 번에 한 열만 변환할 수 있습니다.
Data Analysis|Phân tích dữ liệu|데이터 분석
Analysis Tools:|Công cụ phân tích:|분석 도구:
Labels in first row|Hàng đầu là nhãn|첫째 행 이름표 사용
Output Sheet:|Trang kết quả:|출력 시트:
Input Range (Y / Data):|Vùng dữ liệu (Y):|입력 범위 (Y / 데이터):
Second Range (X / Bins / Sample 2):|Vùng thứ hai (X / khoảng / mẫu 2):|두 번째 범위 (X / 구간 / 표본 2):
Parameter (Alpha/Int/Damp):|Tham số (alpha / kỳ / hệ số):|매개 변수:
Add Watch|Thêm theo dõi|조사식 추가
Add Watch...|Thêm theo dõi...|조사식 추가...
Delete Watch|Xóa theo dõi|조사식 삭제
Watch Window|Cửa sổ theo dõi|조사식 창
Book|Sổ|통합 문서
Select cells to watch:|Chọn ô cần theo dõi:|조사할 셀 선택:
Custom Views|Dạng xem riêng|사용자 지정 보기
Add View|Thêm dạng xem|보기 추가
Views:|Các dạng xem:|보기:
Print settings|Thiết lập in|인쇄 설정
Hidden rows, columns and filter settings|Hàng, cột ẩn và bộ lọc|숨겨진 행, 열 및 필터 설정
No custom views saved in this workbook.|Sổ tính này chưa lưu dạng xem nào.|저장된 사용자 지정 보기가 없습니다.
Arrange Windows|Sắp xếp cửa sổ|창 정렬
Arrange:|Sắp xếp:|정렬:
Tiled|Xếp ô|바둑판식
Cascade|Xếp chồng|계단식
Windows of active workbook|Các cửa sổ của sổ tính này|현재 통합 문서 창
Workbook recalculated|Đã tính lại sổ tính|통합 문서를 다시 계산함
All workbook formulas recalculated|Đã tính lại mọi công thức|모든 수식을 다시 계산함
Created new workbook|Đã tạo sổ tính mới|새 통합 문서를 만듦
Open Workbook|Mở sổ tính|통합 문서 열기
Open Template|Mở mẫu|서식 파일 열기
Save Workbook As|Lưu sổ tính thành|다른 이름으로 저장
Export Active Sheet as CSV / TSV|Xuất trang tính ra CSV / TSV|시트를 CSV / TSV로 내보내기
Export as Vector PDF|Xuất ra PDF|PDF로 내보내기
Track Changes enabled|Đã bật theo dõi thay đổi|변경 내용 추적 켜짐
Track Changes disabled|Đã tắt theo dõi thay đổi|변경 내용 추적 꺼짐
Invalid Data circles enabled|Đã khoanh dữ liệu sai|잘못된 데이터 표시됨
Invalid Data circles cleared|Đã bỏ khoanh dữ liệu sai|잘못된 데이터 표시 해제됨
Insert Picture|Chèn ảnh|그림 삽입
Table Name|Tên bảng|표 이름
Table Name:|Tên bảng:|표 이름:
Resize Table|Đổi vùng của bảng|표 크기 조정
Select the new data range for your table:|Chọn vùng dữ liệu mới của bảng:|표의 새 데이터 범위 선택:
Cleared selection|Đã xóa vùng chọn|선택 영역을 지움
Copied selection|Đã sao chép vùng chọn|선택 영역을 복사함
Cut selection (press Paste or Enter to move)|Đã cắt vùng chọn (Dán hoặc Enter để chuyển)|잘라냄 (붙여넣기 또는 Enter로 이동)
Pasted from clipboard|Đã dán|붙여넣음
Pasted ({})|Đã dán ({})|붙여넣음 ({})
Clipboard has no compatible cells to paste|Không có nội dung nào dán được|붙여넣을 수 있는 내용이 없습니다
Format Painter active (click target cell)|Chổi định dạng: bấm vào ô cần áp dụng|서식 복사 사용 중 (대상 셀 클릭)
Format Painter locked (Esc to cancel)|Đang giữ chổi định dạng (Esc để thôi)|서식 복사 고정 (취소: Esc)
Format Painter cancelled|Đã thôi dùng chổi định dạng|서식 복사 취소됨
Row Height|Chiều cao hàng|행 높이
Row height (points):|Chiều cao hàng (điểm):|행 높이 (포인트):
Column Width|Độ rộng cột|열 너비
Column width (characters):|Độ rộng cột (số ký tự):|열 너비 (문자 수):
Row height set to {} pt|Đã đặt chiều cao hàng {} điểm|행 높이를 {}pt로 설정함
Column width set to {}|Đã đặt độ rộng cột {}|열 너비를 {}(으)로 설정함
Rename Sheet|Đổi tên trang tính|시트 이름 바꾸기
New worksheet name:|Tên mới của trang tính:|새 워크시트 이름:
Show Formulas enabled|Đang hiện công thức|수식 표시 켜짐
Show Formulas disabled|Đã thôi hiện công thức|수식 표시 꺼짐
Removed formula auditing arrows|Đã xóa các mũi tên dò|추적 화살표 제거됨
Zoom reset to 100%|Đã về cỡ 100%|100%로 확대/축소
Gridlines shown|Đã hiện đường lưới|눈금선 표시됨
Gridlines hidden|Đã ẩn đường lưới|눈금선 숨김
Headings shown|Đã hiện tiêu đề hàng, cột|머리글 표시됨
Headings hidden|Đã ẩn tiêu đề hàng, cột|머리글 숨김
Formula Bar shown|Đã hiện thanh công thức|수식 입력줄 표시됨
Formula Bar hidden|Đã ẩn thanh công thức|수식 입력줄 숨김
Toggled AutoFilter|Đã bật / tắt bộ lọc|자동 필터 전환됨
Cleared filters|Đã bỏ lọc|필터 지워짐
Reapplied filters|Đã lọc lại|필터 다시 적용됨
Grouped outline level|Đã nhóm|그룹으로 묶음
Ungrouped outline level|Đã bỏ nhóm|그룹 해제됨
Select a chart, shape, or slicer first|Hãy chọn biểu đồ, hình hoặc bộ cắt trước|먼저 차트, 도형 또는 슬라이서를 선택하세요
No PivotTables to refresh|Không có PivotTable nào để làm mới|새로 고칠 피벗 테이블이 없습니다
Refreshed all PivotTables|Đã làm mới mọi PivotTable|모든 피벗 테이블을 새로 고침
Insert Slicer|Chèn bộ cắt|슬라이서 삽입
Insert Timeline|Chèn đường thời gian|시간 표시 막대 삽입
Select field:|Chọn trường:|필드 선택:
Select date field:|Chọn trường ngày:|날짜 필드 선택:
The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet.|Ô hoặc biểu đồ này nằm trên trang tính được bảo vệ. Hãy bỏ bảo vệ trang tính để thay đổi.|변경하려는 셀 또는 차트가 보호된 시트에 있습니다. 변경하려면 시트 보호를 해제하세요.
Hid selected row(s)|Đã ẩn hàng|행을 숨김
Unhid selected row(s)|Đã hiện lại hàng|행 숨기기 취소함
Hid selected column(s)|Đã ẩn cột|열을 숨김
Unhid selected column(s)|Đã hiện lại cột|열 숨기기 취소함
AutoFit column width applied|Đã tự chỉnh độ rộng cột|열 너비 자동 맞춤 적용됨
AutoFit row height applied|Đã tự chỉnh chiều cao hàng|행 높이 자동 맞춤 적용됨
Cells locked|Đã khóa ô|셀 잠김
Cells unlocked|Đã mở khóa ô|셀 잠금 해제됨
Print Area cleared|Đã bỏ vùng in|인쇄 영역 해제됨
Print Area set to {}|Đã đặt vùng in {}|인쇄 영역을 {}(으)로 설정함
Reset all manual page breaks|Đã bỏ mọi ngắt trang tự đặt|수동 페이지 나누기를 모두 해제함
Move active cell below row 1 or right of column A to insert a page break|Hãy chọn ô dưới hàng 1 hoặc bên phải cột A để chèn ngắt trang|페이지 나누기를 삽입하려면 1행 아래 또는 A열 오른쪽 셀을 선택하세요
Move active cell below row 1 or right of column A to edit page breaks|Hãy chọn ô dưới hàng 1 hoặc bên phải cột A để sửa ngắt trang|페이지 나누기를 편집하려면 1행 아래 또는 A열 오른쪽 셀을 선택하세요
Updated page setup|Đã cập nhật thiết lập trang|페이지 설정을 업데이트함
Panes unfrozen|Đã bỏ cố định|틀 고정 취소됨
Frozen top row|Đã cố định hàng đầu|첫 행 고정됨
Frozen first column|Đã cố định cột đầu|첫 열 고정됨
Frozen panes at {}|Đã cố định tại {}|{}에서 틀 고정됨
Window split at {}|Đã chia cửa sổ tại {}|{}에서 창 나눔
Split removed|Đã bỏ chia cửa sổ|창 나누기 취소됨
Cleared Conditional Formatting rules from entire sheet|Đã xóa định dạng có điều kiện của cả trang tính|시트 전체의 조건부 서식을 지움
Cleared Conditional Formatting rules from selection|Đã xóa định dạng có điều kiện của vùng chọn|선택 영역의 조건부 서식을 지움
Undid last edit|Đã hoàn tác|실행 취소됨
Redid edit|Đã làm lại|다시 실행됨
Workbook structure protected|Đã bảo vệ cấu trúc sổ tính|통합 문서 구조 보호됨
Workbook structure unprotected|Đã bỏ bảo vệ cấu trúc sổ tính|통합 문서 구조 보호 해제됨
Workbook encryption password set (AES-256 on save)|Đã đặt mật khẩu mở tệp (có hiệu lực khi lưu)|열기 암호가 설정됨 (저장 시 적용)
Workbook encryption removed|Đã bỏ mật khẩu mở tệp|암호화 제거됨
Hyperlink removed|Đã bỏ liên kết|하이퍼링크 제거됨
Hyperlink set -> {}|Đã đặt liên kết -> {}|하이퍼링크 설정 -> {}
Opened {}|Đã mở {}|{} 열림
Saved {}|Đã lưu {}|{} 저장됨
Exported {}|Đã xuất {}|{} 내보냄
Exported {} page(s) to {}|Đã xuất {} trang ra {}|{}페이지를 {}(으)로 내보냄
Failed to open {}: {}|Không mở được {}: {}|{}을(를) 열 수 없음: {}
Unable to open {}: {}|Không mở được {}: {}|{}을(를) 열 수 없음: {}
Failed to save: {}|Không lưu được: {}|저장할 수 없음: {}
Save failed: {}|Không lưu được: {}|저장할 수 없음: {}
Failed to export CSV: {}|Không xuất được CSV: {}|CSV로 내보낼 수 없음: {}
Sheet '{}' recalculated|Đã tính lại trang tính '{}'|시트 '{}'을(를) 다시 계산함
Applied Cell Style: {}|Đã áp dụng kiểu ô: {}|셀 스타일 적용: {}
Sorted selection ({})|Đã sắp xếp ({})|정렬됨 ({})
Flash Fill updated {} cell(s)|Điền nhanh đã điền {} ô|빠른 채우기로 셀 {}개 채움
Table style: {}|Kiểu bảng: {}|표 스타일: {}
Inserted picture: {}|Đã chèn ảnh: {}|그림 삽입됨: {}
Inserted {} chart|Đã chèn biểu đồ {}|{} 차트 삽입됨
Inserted {} row(s) at row {}|Đã chèn {} hàng tại hàng {}|{}개 행을 {}행에 삽입함
Deleted {} row(s) at row {}|Đã xóa {} hàng tại hàng {}|{}개 행을 {}행에서 삭제함
Inserted {} column(s)|Đã chèn {} cột|열 {}개 삽입됨
Deleted {} column(s)|Đã xóa {} cột|열 {}개 삭제됨
Insert rows failed: {}|Không chèn được hàng: {}|행을 삽입할 수 없음: {}
Delete rows failed: {}|Không xóa được hàng: {}|행을 삭제할 수 없음: {}
Insert columns failed: {}|Không chèn được cột: {}|열을 삽입할 수 없음: {}
Delete columns failed: {}|Không xóa được cột: {}|열을 삭제할 수 없음: {}
Filled selection {}|Đã điền vùng chọn {}|선택 영역 채움 {}
Tracing {} precedent(s) for {}|Đang dò {} ô nguồn của {}|참조되는 셀 {}개 추적: {}
Tracing {} dependent(s) for {}|Đang dò {} ô phụ thuộc vào {}|참조하는 셀 {}개 추적: {}
No precedents found for {}|Không có ô nguồn nào của {}|{}의 참조되는 셀이 없습니다
No dependents found for {}|Không có ô nào phụ thuộc vào {}|{}을(를) 참조하는 셀이 없습니다
Paste Special ({}) applied|Đã dán đặc biệt ({})|선택하여 붙여넣기 ({}) 적용됨
Renamed table to {}|Đã đổi tên bảng thành {}|표 이름을 {}(으)로 바꿈
Converted {} to range|Đã đổi {} thành vùng thường|{}을(를) 범위로 변환함
Protected sheet '{}'|Đã bảo vệ trang tính '{}'|시트 '{}' 보호됨
Unprotected sheet '{}'|Đã bỏ bảo vệ trang tính '{}'|시트 '{}' 보호 해제됨
Borders: {}|Viền: {}|테두리: {}
Refreshed {}|Đã làm mới {}|{} 새로 고침됨
12.5% Gray|Xám 12,5%|12.5% 회색
25% Gray|Xám 25%|25% 회색
50% Gray|Xám 50%|50% 회색
6.25% Gray|Xám 6,25%|6.25% 회색
75% Gray|Xám 75%|75% 회색
Diagonal Down|Chéo xuống|대각선 아래로
Diagonal Up|Chéo lên|대각선 위로
Horizontal (Top to Bottom)|Ngang (trên xuống dưới)|가로 (위에서 아래로)
Vertical (Left to Right)|Dọc (trái sang phải)|세로 (왼쪽에서 오른쪽으로)
General format cells have no specific number format.|Dạng Chung không áp dụng định dạng số riêng nào.|일반 서식 셀에는 특정 표시 형식이 없습니다.
begins with|bắt đầu bằng|시작 문자
between|nằm giữa|사이에 있음
contains|có chứa|포함
ends with|kết thúc bằng|끝 문자
equal|bằng|같음
greater or equal|lớn hơn hoặc bằng|크거나 같음
greater than|lớn hơn|보다 큼
less or equal|nhỏ hơn hoặc bằng|작거나 같음
less than|nhỏ hơn|보다 작음
not between|không nằm giữa|사이에 없음
not contains|không chứa|포함하지 않음
not equal|khác|같지 않음
equal to|bằng|같음
greater than or equal to|lớn hơn hoặc bằng|크거나 같음
less than or equal to|nhỏ hơn hoặc bằng|작거나 같음
not equal to|khác|같지 않음
Median|Trung vị|중앙값
Simplex LP|Tuyến tính (Simplex LP)|단순 LP
GRG Nonlinear|Phi tuyến (GRG)|GRG 비선형
Evolutionary|Tiến hóa|진화
Paired Two Sample|Hai mẫu ghép cặp|쌍체 비교
Two-Sample Equal Variance|Hai mẫu, phương sai bằng nhau|등분산 가정 두 집단
Two-Sample Unequal Variance|Hai mẫu, phương sai khác nhau|이분산 가정 두 집단
t-Test Mode:|Kiểu kiểm định t:|t-검정 방식:
Auto|Tự động|자동
Below|Phía dưới|아래쪽
Above|Phía trên|위쪽
Exponential|Hàm mũ|지수
Fixed Value|Giá trị cố định|고정 값
Inside End|Bên trong, ở cuối|안쪽 끝에
Inside Base|Bên trong, ở gốc|축에 가깝게
Outside End / Above|Bên ngoài / phía trên|바깥쪽 끝 / 위쪽
Logarithmic|Lôgarit|로그
Moving Average|Trung bình trượt|이동 평균
Polynomial|Đa thức|다항식
Power|Lũy thừa|거듭제곱
Standard Error|Sai số chuẩn|표준 오차
Std Dev|Độ lệch chuẩn|표준 편차
Top Right|Trên, bên phải|오른쪽 위
Comma-separated character offsets where columns split (e.g. 5, 10, 15)|Vị trí ký tự để tách cột, cách nhau bằng dấu phẩy (ví dụ 5, 10, 15)|열을 나눌 문자 위치, 쉼표로 구분 (예: 5, 10, 15)
High Color|Màu điểm cao|높은 점 색
Low Color|Màu điểm thấp|낮은 점 색
Negative Color|Màu điểm âm|음수 점 색
Line|Đường|선
Win/Loss (Stacked)|Thắng/thua|승패
Auto-detect|Tự nhận biết|자동 감지
Comma (,)|Phẩy (,)|쉼표 (,)
Custom...|Tùy chỉnh...|사용자 지정...
Semicolon (;)|Chấm phẩy (;)|세미콜론 (;)
Space ( )|Dấu cách ( )|공백 ( )
UTF-8 with BOM|UTF-8 có BOM|UTF-8 (BOM)
Vietnamese (Windows-1258)|Tiếng Việt (Windows-1258)|베트남어 (Windows-1258)
Western European (Windows-1252)|Tây Âu (Windows-1252)|서유럽어 (Windows-1252)
Column {} ({})|Cột {} ({})|{}열 ({})
Column {}|Cột {}|{}열
Col {}|Cột {}|{}열
e.g. {} or {}|ví dụ {} hoặc {}|예: {} 또는 {}
e.g. {}|ví dụ {}|예: {}
Optional (e.g. {})|Không bắt buộc (ví dụ {})|선택 사항 (예: {})
Optional X range / Bins / Sample 2|Vùng X / khoảng / mẫu 2 (không bắt buộc)|X 범위 / 구간 / 표본 2 (선택)
Optional local .xlsx/.ods path override|Đường dẫn .xlsx/.ods khác (không bắt buộc)|다른 .xlsx/.ods 경로 (선택)
Optional summary result cells (e.g. C5,C6)|Ô kết quả để tóm tắt (ví dụ C5,C6)|요약할 결과 셀 (예: C5,C6)
Cell (e.g. C5)|Ô (ví dụ C5)|셀 (예: C5)
RHS (e.g. 100 or D5)|Giới hạn (100 hoặc D5)|제한값 (100 또는 D5)
Workbook passes accessibility inspection.|Sổ tính đạt yêu cầu trợ năng.|통합 문서가 접근성 검사를 통과했습니다.
Anova: Single Factor|Phân tích phương sai một yếu tố|분산 분석: 일원 배치법
Correlation|Tương quan|상관 분석
Covariance|Hiệp phương sai|공분산 분석
Descriptive Statistics|Thống kê mô tả|기술 통계법
Exponential Smoothing|San bằng hàm mũ|지수 평활법
Histogram|Biểu đồ tần suất|히스토그램
Regression|Hồi quy|회귀 분석
t-Test: Two-Sample|Kiểm định t hai mẫu|t-검정: 두 집단
Column — Clustered|Cột — nhóm|세로 막대 — 묶은
Column — Stacked|Cột — chồng|세로 막대 — 누적
Column — 100% Stacked|Cột — chồng 100%|세로 막대 — 100% 누적
Column — 3D|Cột — 3D|세로 막대 — 3차원
Column — 3D Clustered|Cột — 3D nhóm|세로 막대 — 3차원 묶은
Column — 3D Stacked|Cột — 3D chồng|세로 막대 — 3차원 누적
Column — 3D 100% Stacked|Cột — 3D chồng 100%|세로 막대 — 3차원 100% 누적
Bar — Clustered|Thanh ngang — nhóm|가로 막대 — 묶은
Bar — Stacked|Thanh ngang — chồng|가로 막대 — 누적
Bar — 100% Stacked|Thanh ngang — chồng 100%|가로 막대 — 100% 누적
Bar — 3D Clustered|Thanh ngang — 3D nhóm|가로 막대 — 3차원 묶은
Bar — 3D Stacked|Thanh ngang — 3D chồng|가로 막대 — 3차원 누적
Bar — 3D 100% Stacked|Thanh ngang — 3D chồng 100%|가로 막대 — 3차원 100% 누적
Line with Markers|Đường có điểm đánh dấu|표식이 있는 꺾은선형
Line — Stacked|Đường — chồng|꺾은선형 — 누적
Area|Vùng|영역형
Area — Stacked|Vùng — chồng|영역형 — 누적
Area — 100% Stacked|Vùng — chồng 100%|영역형 — 100% 누적
Pie|Tròn|원형
Pie — Exploded|Tròn — tách miếng|원형 — 쪼개진
Pie — 3D|Tròn — 3D|원형 — 3차원
Pie — 3D Exploded|Tròn — 3D tách miếng|원형 — 3차원 쪼개진
Doughnut|Vành khuyên|도넛형
XY Scatter|Phân tán XY|분산형
XY Scatter with Lines|Phân tán XY có đường nối|직선이 있는 분산형
XY Scatter Smooth|Phân tán XY đường cong|곡선이 있는 분산형
Radar|Mạng nhện|방사형
Radar with Markers|Mạng nhện có điểm|표식이 있는 방사형
Radar — Filled|Mạng nhện — tô kín|채워진 방사형
Waterfall|Thác nước|폭포
Treemap|Bản đồ cây|트리맵
Sunburst|Tia mặt trời|선버스트
Box & Whisker|Hộp và râu|상자 수염 그림
Funnel|Phễu|깔때기형
Bubble|Bong bóng|거품형
Map|Bản đồ|지도
No Calculation|Không tính thêm|계산 없음
% of Row Total|% tổng hàng|행 합계 비율
% of Column Total|% tổng cột|열 합계 비율
% of Grand Total|% tổng cộng|총합계 비율
% of Parent Row Total|% tổng hàng cấp trên|상위 행 합계 비율
% of Parent Column Total|% tổng cột cấp trên|상위 열 합계 비율
Running Total In|Lũy kế theo|누계
% Running Total In|% lũy kế theo|누계 비율
Difference From|Chênh lệch so với|차이
% Difference From|% chênh lệch so với|차이 비율
Rank Smallest to Largest|Xếp hạng nhỏ đến lớn|오름차순 순위
Rank Largest to Smallest|Xếp hạng lớn đến nhỏ|내림차순 순위
HMS-ECELL Help|Trợ giúp HMS-ECELL|HMS-ECELL 도움말
Help Topics|Chủ đề trợ giúp|도움말 항목
Keyboard Shortcuts|Phím tắt|바로 가기 키
About|Giới thiệu|정보
Shortcut|Phím tắt|바로 가기 키
Action|Tác dụng|작업
Filter shortcuts (e.g. Ctrl, Paste, Link, Formula)...|Lọc phím tắt (ví dụ Ctrl, dán, công thức)...|바로 가기 키 필터 (예: Ctrl, 수식)...
Help|Trợ giúp|도움말
Clipboard|Bộ nhớ tạm|클립보드
Navigation|Di chuyển|탐색
Editing|Sửa|편집
Sheets|Trang tính|시트
Formatting|Định dạng|서식
Rows & Cols|Hàng và cột|행 및 열
View|Xem|보기
Review|Xem lại|검토
Developer|Nhà phát triển|개발 도구
File|Tệp|파일
Open HMS-ECELL Help topics|Mở trợ giúp HMS-ECELL|HMS-ECELL 도움말 열기
Copy / Cut / Paste (formulas & formats)|Sao chép / cắt / dán (công thức và định dạng)|복사 / 잘라내기 / 붙여넣기
Paste Special (Values, Formulas, Formats, Transpose, Ops)|Dán đặc biệt (giá trị, công thức, định dạng, đổi hàng cột, phép tính)|선택하여 붙여넣기 (값, 수식, 서식, 행/열 바꿈, 연산)
Move active cell or commit edit|Chuyển ô hoặc nhập xong|셀 이동 또는 입력 완료
End Mode jump / Toggle Extend Selection mode|Nhảy tới cuối vùng / bật tắt mở rộng vùng chọn|끝 모드 이동 / 선택 확장 모드 전환
Toggle Add or Remove Selection mode|Bật tắt chọn thêm vùng|선택 추가/제거 모드 전환
Select Visible Cells Only / Current Region (Ctrl+*)|Chỉ chọn ô đang hiện / vùng hiện tại (Ctrl+*)|보이는 셀만 선택 / 현재 영역 (Ctrl+*)
Scroll left / right one viewport|Cuộn trái / phải một màn hình|한 화면 왼쪽 / 오른쪽 스크롤
Scroll active cell back into view|Cuộn về ô đang chọn|활성 셀이 보이도록 스크롤
Switch to previous / next worksheet|Sang trang tính trước / sau|이전 / 다음 워크시트로 전환
Open Data Validation / AutoFilter / Pick From List dropdown|Mở danh sách thả xuống / bộ lọc / chọn từ danh sách|유효성 / 필터 / 목록 드롭다운 열기
Go To / Go To Special|Đi tới / đi tới đặc biệt|이동 / 이동 옵션
Select entire column / row|Chọn cả cột / cả hàng|전체 열 / 행 선택
Open context menu at active cell|Mở menu chuột phải tại ô|활성 셀에서 상황에 맞는 메뉴 열기
Edit active cell (or toggle cell edit mode)|Sửa ô đang chọn|활성 셀 편집
Insert new line inside cell|Xuống dòng trong ô|셀 안에서 줄 바꿈
Fill all selected cells with current entry|Điền nội dung vào mọi ô đang chọn|선택한 모든 셀에 입력
Expand / collapse Formula Bar|Mở rộng / thu gọn thanh công thức|수식 입력줄 확장 / 축소
Cycle reference style (A1 -> $A$1 -> A$1 -> $A1)|Đổi kiểu tham chiếu (A1 -> $A$1 -> A$1 -> $A1)|참조 유형 전환 (A1 -> $A$1 -> A$1 -> $A1)
Redo last undone action|Làm lại thao tác vừa hoàn tác|취소한 작업 다시 실행
Insert current date / current time|Chèn ngày / giờ hiện tại|현재 날짜 / 시간 삽입
Copy formula / value from cell above|Chép công thức / giá trị của ô phía trên|위 셀의 수식 / 값 복사
Insert or Edit Hyperlink|Chèn hoặc sửa liên kết|하이퍼링크 삽입 또는 편집
Fill Down / Fill Right|Điền xuống / điền sang phải|아래로 / 오른쪽으로 채우기
Flash Fill|Điền nhanh|빠른 채우기
Auto-fill down to adjacent data extent|Tự điền xuống hết vùng dữ liệu bên cạnh|인접 데이터 끝까지 자동 채우기
AutoSum|Tính tổng nhanh|자동 합계
Toggle Ribbon KeyTips badges|Bật tắt phím gợi ý trên thanh công cụ|리본 키 팁 전환
Open Move/Copy/Values/Formats/Link menu|Mở menu chuyển / sao chép / giá trị / định dạng / liên kết|이동/복사/값/서식/링크 메뉴 열기
Duplicate worksheet to drop position|Nhân bản trang tính tới chỗ thả|놓은 위치에 워크시트 복제
Insert new worksheet|Chèn trang tính mới|새 워크시트 삽입
Open Format Cells dialog|Mở hộp Định dạng ô|셀 서식 대화 상자 열기
Focus Ribbon Font / Font Size selector|Tới ô chọn phông chữ / cỡ chữ|글꼴 / 글꼴 크기 선택으로 이동
Bold / Italic / Underline / Strikethrough|Đậm / nghiêng / gạch chân / gạch ngang|굵게 / 기울임꼴 / 밑줄 / 취소선
Number (#,##0.00) / Currency / Percentage format|Dạng số (#,##0.00) / tiền tệ / phần trăm|숫자 (#,##0.00) / 통화 / 백분율 서식
Hide / Unhide selected rows|Ẩn / hiện hàng đang chọn|선택한 행 숨기기 / 취소
Hide / Unhide selected columns|Ẩn / hiện cột đang chọn|선택한 열 숨기기 / 취소
Paste Defined Name or Table into formula|Chèn tên vùng hoặc bảng vào công thức|이름 또는 표를 수식에 붙여넣기
Insert Function / Name Manager|Chèn hàm / quản lý tên|함수 삽입 / 이름 관리자
Select Direct Precedents / Direct Dependents|Chọn ô nguồn / ô phụ thuộc trực tiếp|직접 참조되는 셀 / 참조하는 셀 선택
Show Formulas / Recalculate Workbook|Hiện công thức / tính lại sổ tính|수식 표시 / 통합 문서 다시 계산
Calculate Active Sheet / Calculate All Formulas|Tính trang hiện tại / tính mọi công thức|현재 시트 계산 / 모든 수식 계산
Collapse or expand the Ribbon toolbar|Thu gọn hoặc mở thanh công cụ|리본 축소 또는 확장
Insert or Edit Cell Comment/Note|Chèn hoặc sửa chú thích ô|셀 메모 삽입 또는 편집
Automation Console / VBA Inspector|Bảng tự động hóa / xem mã VBA|자동화 콘솔 / VBA 검사기
New / Open / Save / Save As|Mới / mở / lưu / lưu thành|새로 만들기 / 열기 / 저장 / 다른 이름으로 저장
Pareto|Pareto|파레토
Bubble 3D|Bong bóng 3D|3차원 거품형
Stock (HLC)|Chứng khoán (cao, thấp, đóng cửa)|주식형 (고가-저가-종가)
Stock (OHLC)|Chứng khoán (mở, cao, thấp, đóng cửa)|주식형 (시가-고가-저가-종가)
Surface (3D Contour)|Bề mặt (đường mức 3D)|표면형 (3차원)
Surface (2D Heatmap)|Bề mặt (bản đồ nhiệt 2D)|표면형 (2차원)
Surface (Wireframe)|Bề mặt (khung dây)|표면형 (골격형)
Combo — Clustered Column + Line|Kết hợp — cột nhóm và đường|콤보 — 묶은 세로 막대 + 꺾은선
Combo — Clustered Column + Line (Secondary Y)|Kết hợp — cột nhóm và đường (trục Y phụ)|콤보 — 묶은 세로 막대 + 꺾은선 (보조 축)
Database|Cơ sở dữ liệu|데이터베이스
Date & Time|Ngày và giờ|날짜/시간
Engineering|Kỹ thuật|공학
Financial|Tài chính|재무
Logical|Lôgic|논리
Lookup & Reference|Tra cứu và tham chiếu|찾기/참조 영역
Math & Trig|Toán và lượng giác|수학/삼각
Statistical|Thống kê|통계
Rows:|Hàng:|행:
Columns:|Cột:|열:
Values:|Giá trị:|값:
Filters:|Bộ lọc:|필터:
+ Row|+ Hàng|+ 행
+ Column|+ Cột|+ 열
+ Value|+ Giá trị|+ 값
+ Filter|+ Bộ lọc|+ 필터
(Worksheet Range / Table)|(Vùng / bảng trên trang tính)|(워크시트 범위 / 표)
PivotChart...|Biểu đồ Pivot...|피벗 차트...
Set Grouping|Nhóm lại|그룹 설정
"""
