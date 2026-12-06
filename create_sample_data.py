import os
import pandas as pd

BASE_DIR = r"f:\Nghiên cứu tài thính_Kế toán\ExpenseGuard_PoC"
DATA_DIR = os.path.join(BASE_DIR, "data")
os.makedirs(DATA_DIR, exist_ok=True)


def create_sample_excel():
    # 1. Sheet Ngan_Sach (Budget for 2026-11)
    budgets = [
        {"Thang": "2026-11", "Phong_Ban": "Nhân sự", "Ma_Nhom": "EXP-01", "Ten_Nhom": "Nhân sự & Phúc lợi", "Han_Muc_VND": 150_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-02", "Ten_Nhom": "Mặt bằng & Tiện ích", "Han_Muc_VND": 40_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Marketing", "Ma_Nhom": "EXP-03", "Ten_Nhom": "Marketing & Quảng cáo", "Han_Muc_VND": 50_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Kinh doanh", "Ma_Nhom": "EXP-04", "Ten_Nhom": "Tiếp khách & Công tác", "Han_Muc_VND": 20_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-05", "Ten_Nhom": "Công cụ & Phần mềm", "Han_Muc_VND": 25_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Kinh doanh", "Ma_Nhom": "EXP-06", "Ten_Nhom": "Giá vốn / Thuê ngoài", "Han_Muc_VND": 65_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-07", "Ten_Nhom": "Logistics & Vận chuyển", "Han_Muc_VND": 15_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-08", "Ten_Nhom": "Dịch vụ chuyên môn", "Han_Muc_VND": 22_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-09", "Ten_Nhom": "Tài chính & Ngân hàng", "Han_Muc_VND": 4_000_000},
        {"Thang": "2026-11", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-10", "Ten_Nhom": "Thuế, Phí & Khác", "Han_Muc_VND": 6_000_000},
    ]

    # 2. Sheet Giao_Dich_Chi (100 realistic rows: mix of accented Vietnamese + unaccented bank SMS)
    txs = [
        # EXP-01: Nhân sự & Phúc lợi (8 rows)
        ("2026-11-05", "GD001", 85_000_000, "Chi lương nhân viên tháng 10/2026 đợt 1", "Kế toán", "Nhân sự", "Có", "EXP-01"),
        ("2026-11-06", "GD002", 18_500_000, "Nộp BHXH BHYT BHTN tháng 11/2026", "Kế toán", "Nhân sự", "Có", "EXP-01"),
        ("2026-11-12", "GD003", 4_200_000, "Thanh toán tiền ăn trưa văn phòng tháng 11", "Hành chính", "Nhân sự", "Có", "EXP-01"),
        ("2026-11-18", "GD004", 3_500_000, "Chi tổ chức sinh nhật nhân viên tháng 11", "Hành chính", "Nhân sự", "Không", "EXP-01"),
        ("2026-11-25", "GD005", 5_000_000, "Thưởng KPI xuất sắc nhóm Sale tháng 11", "Kế toán", "Nhân sự", "Có", "EXP-01"),
        ("2026-11-26", "GD061", 12_000_000, "Chi lương nhân viên thử việc và CTV đợt 2", "Kế toán", "Nhân sự", "Có", "EXP-01"),
        ("2026-11-27", "GD062", 4_800_000, "Chi teambuilding gắn kết nhân sự quý 4", "Hành chính", "Nhân sự", "Có", "EXP-01"),
        ("2026-11-28", "GD063", 2_200_000, "Mua bảo hiểm tai nạn bổ sung cho nhân viên", "Nhân sự", "Nhân sự", "Có", "EXP-01"),

        # EXP-02: Mặt bằng & Tiện ích (9 rows)
        ("2026-11-01", "GD006", 22_000_000, "Thanh toán tiền thuê văn phòng tầng 5 tháng 11", "Kế toán", "Vận hành", "Có", "EXP-02"),
        ("2026-11-04", "GD007", 3_450_000, "Thanh toán tiền điện EVN tháng 11", "Hành chính", "Vận hành", "Có", "EXP-02"),
        ("2026-11-04", "GD008", 680_000, "Thanh toán cước internet cáp quang VNPT T11", "Hành chính", "Vận hành", "Có", "EXP-02"),
        ("2026-11-08", "GD009", 450_000, "Thanh toán tiền nước sinh hoạt văn phòng", "Hành chính", "Vận hành", "Có", "EXP-02"),
        ("2026-11-10", "GD010", 1_200_000, "Phí gửi xe máy tháng 11 cho nhân viên", "Hành chính", "Vận hành", "Không", "EXP-02"),
        ("2026-11-15", "GD011", 1_500_000, "Dịch vụ vệ sinh văn phòng định kỳ T11", "Hành chính", "Vận hành", "Có", "EXP-02"),
        ("2026-11-19", "GD064", 850_000, "Nộp phí dịch vụ quản lý tòa nhà tháng 11", "Hành chính", "Vận hành", "Có", "EXP-02"),
        ("2026-11-22", "GD065", 620_000, "Thanh toán cước internet dự phòng Viettel", "IT", "Vận hành", "Có", "EXP-02"),
        ("2026-11-26", "GD066", 1_100_000, "Tiền điện điều hòa ngoài giờ văn phòng T11", "Hành chính", "Vận hành", "Có", "EXP-02"),

        # EXP-03: Marketing & Quảng cáo (11 rows - pushes >100% Red + includes GD017 Anomaly!)
        ("2026-11-02", "GD012", 5_500_000, "Nạp tiền chạy quảng cáo Facebook Ads chiến dịch T11", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-07", "GD013", 4_800_000, "Thanh toán Google Ads từ khóa tìm kiếm T11", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-11", "GD014", 3_200_000, "In ấn standee banner hội thảo khách hàng", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-14", "GD015", 6_000_000, "Booking KOL review sản phẩm trên TikTok", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-19", "GD016", 4_500_000, "Chạy quảng cáo Facebook Ads đợt 2 tháng 11", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-22", "GD017", 19_500_000, "Chạy quảng cáo Facebook Ads đợt 3 tăng ngân sách đột xuất", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-26", "GD018", 2_500_000, "Thiết kế video quảng cáo sản phẩm mới", "LanMKT", "Marketing", "Không", "EXP-03"),
        ("2026-11-27", "GD067", 4_200_000, "Chạy quảng cáo TikTok Ads chiến dịch Black Friday", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-28", "GD068", 3_100_000, "Thanh toán Google Ads remarketing tuần 4", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-29", "GD069", 2_800_000, "Chi phí tổ chức hội thảo mini giới thiệu giải pháp", "LanMKT", "Marketing", "Có", "EXP-03"),
        ("2026-11-30", "GD070", 1_900_000, "In brochure và tờ rơi sự kiện cuối tháng", "LanMKT", "Marketing", "Không", "EXP-03"),

        # EXP-04: Tiếp khách & Công tác (11 rows - hits Yellow 80-100%, includes unaccented abbreviated!)
        ("2026-11-03", "GD019", 2_100_000, "Tiếp khách đối tác ABC tại nhà hàng Sen Tây Hồ", "MinhKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-09", "GD020", 3_200_000, "Vé máy bay khứ hồi Hà Nội - TP HCM công tác", "HùngKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-11", "GD021", 2_400_000, "Tiền khách sạn công tác Sài Gòn 2 đêm", "HùngKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-15", "GD022", 1_350_000, "Ck a Hung grab + an trua doi tac", "HùngKD", "Kinh doanh", "Không", "EXP-04"),
        ("2026-11-20", "GD023", 1_800_000, "Thanh toán cước taxi Grab đi gặp khách hàng", "MinhKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-24", "GD024", 1_900_000, "Tiếp khách ký hợp đồng dự án mới", "MinhKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-27", "GD025", 850_000, "Ck chi Hoa tien cafe voi khach", "HoaKD", "Kinh doanh", "Không", "EXP-04"),
        ("2026-11-28", "GD071", 1_600_000, "Tiếp khách ăn tối bàn kế hoạch hợp tác Q1", "MinhKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-29", "GD072", 1_450_000, "Vé tàu xe và công tác phí đi Hải Phòng", "HùngKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-29", "GD073", 950_000, "Cước taxi đi gặp đối tác tại khu công nghiệp", "HoaKD", "Kinh doanh", "Có", "EXP-04"),
        ("2026-11-30", "GD074", 700_000, "Chi tiếp khách cafe trao đổi báo giá", "MinhKD", "Kinh doanh", "Không", "EXP-04"),

        # EXP-05: Công cụ & Phần mềm (10 rows)
        ("2026-11-03", "GD026", 3_800_000, "Gia hạn máy chủ AWS Cloud tháng 11", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-05", "GD027", 1_200_000, "Mua bản quyền phần mềm kế toán MISA SME", "Kế toán", "Vận hành", "Có", "EXP-05"),
        ("2026-11-08", "GD028", 950_000, "Thanh toán tài khoản Zoom Pro và Google Workspace", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-14", "GD029", 1_500_000, "Mua văn phòng phẩm giấy in mực in tháng 11", "Hành chính", "Vận hành", "Có", "EXP-05"),
        ("2026-11-21", "GD030", 1_100_000, "Gia hạn công cụ AI ChatGPT Plus cho team", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-28", "GD031", 7_500_000, "Mua 1 màn hình Dell và bàn phím cho nhân viên mới", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-28", "GD075", 1_800_000, "Gia hạn phần mềm quản lý công việc Jira & Notion", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-29", "GD076", 1_400_000, "Mua thiết bị mạng router Wifi văn phòng", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-29", "GD077", 650_000, "Gia hạn tên miền và chứng chỉ SSL cloud", "IT", "Vận hành", "Có", "EXP-05"),
        ("2026-11-30", "GD078", 900_000, "Mua văn phòng phẩm bút sổ và kẹp tài liệu", "Hành chính", "Vận hành", "Không", "EXP-05"),

        # EXP-06: Giá vốn / Thuê ngoài (9 rows - includes GD036 Anomaly!)
        ("2026-11-04", "GD032", 8_500_000, "Thanh toán thuê ngoài freelancer lập trình module", "PM", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-10", "GD033", 7_200_000, "Nhập hàng hóa lô 1 phục vụ đơn hàng HD201", "Kho", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-16", "GD034", 6_800_000, "Thuê ngoài outsource thiết kế giao diện dự án B", "PM", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-23", "GD035", 7_500_000, "Mua vật tư triển khai dự án khách hàng XYZ", "Kho", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-27", "GD036", 24_000_000, "Thanh toán hợp đồng thuê ngoài gấp phát sinh dự án lớn", "PM", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-28", "GD079", 4_200_000, "Thuê ngoài freelancer kiểm thử phần mềm dự án C", "PM", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-29", "GD080", 3_900_000, "Nhập hàng hóa bổ sung cho đơn hàng đại lý", "Kho", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-29", "GD081", 2_800_000, "Mua vật tư đóng gói và phụ kiện đi kèm sản phẩm", "Kho", "Kinh doanh", "Có", "EXP-06"),
        ("2026-11-30", "GD082", 5_100_000, "Thanh toán outsource viết tài liệu kỹ thuật dự án", "PM", "Kinh doanh", "Không", "EXP-06"),

        # EXP-07: Logistics & Vận chuyển (9 rows)
        ("2026-11-05", "GD037", 1_400_000, "Cước chuyển phát nhanh Viettel Post đơn hàng T11", "Kho", "Vận hành", "Có", "EXP-07"),
        ("2026-11-12", "GD038", 1_650_000, "Phí giao hàng Giao Hàng Nhanh GHN tuần 2", "Kho", "Vận hành", "Có", "EXP-07"),
        ("2026-11-18", "GD039", 1_200_000, "Thuê xe tải vận chuyển hàng hóa đi tỉnh", "Kho", "Vận hành", "Có", "EXP-07"),
        ("2026-11-22", "GD040", 950_000, "Cước gửi bưu phẩm hợp đồng cho khách hàng", "Hành chính", "Vận hành", "Có", "EXP-07"),
        ("2026-11-26", "GD041", 1_100_000, "Phí bốc xếp và giao nhận hàng tại kho", "Kho", "Vận hành", "Không", "EXP-07"),
        ("2026-11-27", "GD083", 1_300_000, "Cước vận chuyển Viettel Post tuần 4", "Kho", "Vận hành", "Có", "EXP-07"),
        ("2026-11-28", "GD084", 1_150_000, "Phí giao hàng hỏa tốc nội thành qua GHN", "Kho", "Vận hành", "Có", "EXP-07"),
        ("2026-11-29", "GD085", 850_000, "Thuê xe tải nhỏ giao hàng đại lý Bắc Ninh", "Kho", "Vận hành", "Có", "EXP-07"),
        ("2026-11-30", "GD086", 700_000, "Gửi bưu phẩm chứng từ quyết toán cho đối tác", "Kế toán", "Vận hành", "Có", "EXP-07"),

        # EXP-08: Dịch vụ chuyên môn (7 rows)
        ("2026-11-07", "GD042", 4_500_000, "Phí dịch vụ tư vấn pháp lý hợp đồng tháng 11", "Kế toán", "Vận hành", "Có", "EXP-08"),
        ("2026-11-13", "GD043", 3_000_000, "Phí đăng tin tuyển dụng trên TopCV VietnamWorks", "Nhân sự", "Vận hành", "Có", "EXP-08"),
        ("2026-11-20", "GD044", 4_000_000, "Khóa đào tạo kỹ năng bán hàng cho nhân viên", "Nhân sự", "Vận hành", "Có", "EXP-08"),
        ("2026-11-25", "GD045", 2_500_000, "Phí dịch vụ kiểm toán sổ sách quý 3", "Kế toán", "Vận hành", "Có", "EXP-08"),
        ("2026-11-27", "GD087", 2_200_000, "Thuê dịch vụ tư vấn đăng ký nhãn hiệu", "Hành chính", "Vận hành", "Có", "EXP-08"),
        ("2026-11-28", "GD088", 1_800_000, "Khóa đào tạo ứng dụng AI cho khối văn phòng", "Nhân sự", "Vận hành", "Có", "EXP-08"),
        ("2026-11-30", "GD089", 1_500_000, "Phí dịch vụ tuyển dụng nhân sự IT", "Nhân sự", "Vận hành", "Có", "EXP-08"),

        # EXP-09: Tài chính & Ngân hàng (7 rows)
        ("2026-11-05", "GD046", 110_000, "Phí chuyển khoản liên ngân hàng Vietcombank", "Kế toán", "Vận hành", "Có", "EXP-09"),
        ("2026-11-15", "GD047", 550_000, "Phí duy trì tài khoản và SMS Banking doanh nghiệp", "Kế toán", "Vận hành", "Có", "EXP-09"),
        ("2026-11-20", "GD048", 1_450_000, "Trả lãi vay ngắn hạn ngân hàng MB tháng 11", "Kế toán", "Vận hành", "Có", "EXP-09"),
        ("2026-11-28", "GD049", 220_000, "Phí thường niên thẻ tín dụng doanh nghiệp", "Kế toán", "Vận hành", "Có", "EXP-09"),
        ("2026-11-28", "GD090", 165_000, "Phí chuyển khoản quốc tế thanh toán phần mềm", "Kế toán", "Vận hành", "Có", "EXP-09"),
        ("2026-11-29", "GD091", 320_000, "Phí quản lý tài khoản ngân hàng Techcombank T11", "Kế toán", "Vận hành", "Có", "EXP-09"),
        ("2026-11-30", "GD092", 180_000, "Phi SMS Banking va sao ke ngan hang ACB", "Kế toán", "Vận hành", "Có", "EXP-09"),

        # EXP-10: Thuế, Phí & Khác (6 rows)
        ("2026-11-10", "GD050", 2_000_000, "Nộp lệ phí môn bài bổ sung chi nhánh", "Kế toán", "Vận hành", "Có", "EXP-10"),
        ("2026-11-17", "GD051", 850_000, "Nộp tiền phạt chậm nộp tờ khai thuế", "Kế toán", "Vận hành", "Không", "EXP-10"),
        ("2026-11-24", "GD052", 600_000, "Lệ phí công chứng hồ sơ doanh nghiệp", "Hành chính", "Vận hành", "Có", "EXP-10"),
        ("2026-11-27", "GD093", 450_000, "Lệ phí công chứng hợp đồng thuê kho", "Hành chính", "Vận hành", "Có", "EXP-10"),
        ("2026-11-28", "GD094", 500_000, "Nộp tiền phạt vi phạm hành chính giao hàng", "Kho", "Vận hành", "Không", "EXP-10"),
        ("2026-11-29", "GD095", 350_000, "Lệ phí cấp lại giấy đăng ký kinh doanh", "Hành chính", "Vận hành", "Có", "EXP-10"),

        # Ambiguous / vague descriptions needing human review (4 rows)
        ("2026-11-19", "GD053", 900_000, "Ck a Tuan xu ly viec T11", "TuấnKD", "Kinh doanh", "Không", "CAN_DUYET"),
        ("2026-11-21", "GD054", 1_750_000, "Chi thanh toán đơn hàng lẻ cho chị Mai", "MaiHC", "Vận hành", "Không", "CAN_DUYET"),
        ("2026-11-28", "GD096", 1_200_000, "Chuyen khoan anh Long chi ho cong viec", "LongKD", "Kinh doanh", "Không", "CAN_DUYET"),
        ("2026-11-29", "GD097", 650_000, "Thanh toan chi phi phat sinh thang 11", "Hành chính", "Vận hành", "Không", "CAN_DUYET"),

        # Internal transfers - MUST BE EXCLUDED (4 rows)
        ("2026-11-02", "GD055", 50_000_000, "Chuyển tiền nội bộ sang TK Techcombank công ty", "Kế toán", "Vận hành", "Không", "EXCLUDED_INTERNAL"),
        ("2026-11-14", "GD056", 30_000_000, "Chuyển khoản nội bộ nộp quỹ tiền mặt VCB", "Kế toán", "Vận hành", "Không", "EXCLUDED_INTERNAL"),
        ("2026-11-25", "GD057", 25_000_000, "Điều chuyển vốn giữa 2 tài khoản MB và VCB cty", "Kế toán", "Vận hành", "Không", "EXCLUDED_INTERNAL"),
        ("2026-11-29", "GD098", 15_000_000, "Chuyen tien noi bo sang tai khoan ACB", "Kế toán", "Vận hành", "Không", "EXCLUDED_INTERNAL"),

        # Employee Advances (TK 141) - MUST BE EXCLUDED (3 rows)
        ("2026-11-08", "GD058", 10_000_000, "Tạm ứng cho nhân viên Hùng đi công tác Đà Nẵng", "HùngKD", "Kinh doanh", "Không", "EXCLUDED_ADVANCE"),
        ("2026-11-16", "GD059", 5_000_000, "Chi tạm ứng tiền mua thiết bị cho anh Nam IT", "NamIT", "Vận hành", "Không", "EXCLUDED_ADVANCE"),
        ("2026-11-28", "GD099", 4_000_000, "Tam ung cong tac phi cho chi Lan Marketing", "LanMKT", "Marketing", "Không", "EXCLUDED_ADVANCE"),

        # Duplicate transactions - MUST BE EXCLUDED (2 rows: exact duplicates of GD007 and GD028)
        ("2026-11-04", "GD060", 3_450_000, "Thanh toán tiền điện EVN tháng 11", "Hành chính", "Vận hành", "Có", "EXCLUDED_DUPLICATE"),
        ("2026-11-08", "GD100", 950_000, "Thanh toán tài khoản Zoom Pro và Google Workspace", "IT", "Vận hành", "Có", "EXCLUDED_DUPLICATE"),
    ]

    df_budget = pd.DataFrame(budgets)
    df_tx = pd.DataFrame(
        txs,
        columns=["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Phong_Ban", "Co_Hoa_Don", "Nhan_Chuan_Test"],
    )

    out_path = os.path.join(DATA_DIR, "chi_phi_mau.xlsx")
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_tx.to_excel(writer, sheet_name="Giao_Dich_Chi", index=False)
        df_budget.to_excel(writer, sheet_name="Ngan_Sach", index=False)

    print(f"Created {out_path} with {len(df_tx)} transactions and {len(df_budget)} budget rows.")


if __name__ == "__main__":
    create_sample_excel()
