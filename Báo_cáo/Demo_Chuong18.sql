/* ==============================================================================
   FILE 2: MinhHoa_Chuong18.sql
   ĐỀ TÀI: CHƯƠNG 18 - CÁC CHIẾN LƯỢC XỬ LÝ TRUY VẤN (QUERY PROCESSING STRATEGIES)
   MỤC ĐÍCH:
     - Minh họa trực quan, đầy đủ toàn bộ các mục và tiểu mục từ 18.1 đến 18.9,
       bám sát 100% nội dung file báo cáo Word (BaoCao_Chuong18TongHop.docx).
     - Các mục con được phân tách rõ ràng bằng các khối comment để thuận tiện
       bôi đen chạy từng phần khi thuyết trình.
   HƯỚNG DẪN THUYẾT TRÌNH TRONG SSMS:
     1. Chạy file TaoDB_NhapData_Chuong18.sql trước để tạo DB, bảng và dữ liệu.
     2. Nhấn Ctrl + M ("Include Actual Execution Plan") để bật hiển thị cây thực thi.
     3. Bôi đen từng mục từ 18.1 -> 18.9 và nhấn F5 để chạy minh họa.
   ============================================================================== */

USE CHUONG18_DBMS;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO


-- ##############################################################################
-- MỞ ĐẦU: GIỚI THIỆU CHUNG — 4 BƯỚC XỬ LÝ TRUY VẤN SQL TRONG DBMS
--   • Bước 1 — Phân tích (Scanning, Parsing, Validating): Tách từ khóa, kiểm tra
--              cú pháp và kiểm tra tên bảng/cột trong danh mục hệ thống (Catalog).
--   • Bước 2 — Dịch sang đại số quan hệ: Tách thành các khối truy vấn (Query Blocks)
--              và biểu diễn bằng cây truy vấn (Query Tree) — Mục 18.1.
--   • Bước 3 — Tối ưu hóa (Query Optimization): Chọn thuật toán cho từng phép toán
--              (Sắp xếp 18.2, Chọn 18.3, Nối 18.4, Chiếu/Gộp 18.5-18.6) tốn ít I/O nhất.
--   • Bước 4 — Thực thi: Runtime database processor chạy kế hoạch và trả kết quả.
-- ##############################################################################

-- Minh họa Bước 1: DBMS tra cứu Danh mục hệ thống (Catalog) để kiểm tra bảng & cột
SELECT TABLE_SCHEMA, TABLE_NAME, COLUMN_NAME, DATA_TYPE
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME IN ('DEPARTMENT', 'EMPLOYEE', 'PROJECT', 'WORKS_ON')
ORDER BY TABLE_NAME, ORDINAL_POSITION;
GO


-- ##############################################################################
-- MỤC 18.1: DỊCH TRUY VẤN SQL SANG ĐẠI SỐ QUAN HỆ VÀ CÁC TOÁN TỬ KHÁC
-- ##############################################################################

-- ==============================================================================
-- 18.1 (a) Khối truy vấn (Query Block), Truy vấn lồng không tương quan
--          (Uncorrelated Subquery) và Toán tử hàm gộp ℑ
-- ==============================================================================
-- Ví dụ trong báo cáo: Tìm họ tên nhân viên (ở bất kỳ phòng nào) có lương cao hơn
-- lương cao nhất của phòng 5.

-- [1] Câu truy vấn gốc (gồm 2 khối truy vấn SELECT - FROM - WHERE):
SELECT Lname, Fname, Salary
FROM dbo.EMPLOYEE
WHERE Salary > (
    SELECT MAX(Salary)
    FROM dbo.EMPLOYEE
    WHERE Dno = 5
);

-- [2] Khối trong (Inner Block): ℑ MAX Salary (σ Dno=5 (EMPLOYEE))
--     Không dùng biến của khối ngoài nên chỉ tính đúng 1 lần -> Trả về hằng số c = 40.000
SELECT MAX(Salary) AS c_KhoiTrong
FROM dbo.EMPLOYEE
WHERE Dno = 5;

-- [3] Khối ngoài (Outer Block): π Lname, Fname (σ Salary > c (EMPLOYEE))
--     Dùng kết quả c = 40.000 như hằng số -> Trả về Jennifer Wallace (43.000) và James Borg (250.000)
SELECT Lname, Fname, Salary
FROM dbo.EMPLOYEE
WHERE Salary > 40000;
GO

-- ==============================================================================
-- 18.1 (b) Truy vấn con tương quan (Correlated Subquery) & Khử lồng (Unnesting)
-- ==============================================================================
-- Khối trong dùng biến E.Dno của khối ngoài trong WHERE; thay vì tính lặp lại cho
-- từng dòng của khối ngoài, DBMS khử lồng (unnest) thành phép kết nối:
SELECT E.Fname, E.Lname, E.Salary, E.Dno
FROM dbo.EMPLOYEE E
WHERE EXISTS (
    SELECT 1
    FROM dbo.PROJECT P
    WHERE P.Dnum = E.Dno AND P.Pnumber = 1
);
GO

-- ==============================================================================
-- 18.1.1 Toán tử bổ sung: Semi-Join (Bán kết nối) và Anti-Join (Phản kết nối)
-- ==============================================================================

-- a) Semi-Join (Ký hiệu sách: T1.X S= T2.Y | Đại số quan hệ: T1 ⋉ T2)
--    + Dùng để khử lồng: EXISTS, IN, ANY.
--    + Cách hoạt động: Một dòng của T1 được trả về ngay khi khớp với 1 giá trị bất kỳ
--      của T2, không tìm thêm (mỗi dòng T1 xuất hiện tối đa 1 lần).
--    + Ví dụ Q(SJ): Đếm số phòng ban có nhân viên lương trên 200.000.
--    + Bật Execution Plan (Ctrl+M): Xuất hiện toán tử "Left Semi Join" -> Kết quả = 1
SELECT COUNT(*) AS SoPhongBan_Q_SJ
FROM dbo.DEPARTMENT D
WHERE D.Dnumber IN (
    SELECT E.Dno
    FROM dbo.EMPLOYEE E
    WHERE E.Salary > 200000
);

--    [Chứng minh tại sao KHÔNG dùng Inner Join]:
--    Nếu xét điều kiện lương >= 25.000 (Phòng 5 có 4 nhân viên thỏa mãn), Inner Join
--    sẽ nhân bản phòng 5 thành 4 dòng làm COUNT(*) đếm sai (ra 7 thay vì 3 phòng ban),
--    trong khi Semi-Join dừng ngay khi gặp nhân viên đầu tiên nên đếm đúng 3 phòng ban:
SELECT
    (SELECT COUNT(*)
     FROM dbo.DEPARTMENT D
     INNER JOIN dbo.EMPLOYEE E ON D.Dnumber = E.Dno
     WHERE E.Salary >= 25000) AS DemSai_NeuDung_InnerJoin,
    (SELECT COUNT(*)
     FROM dbo.DEPARTMENT D
     WHERE D.Dnumber IN (SELECT E.Dno FROM dbo.EMPLOYEE E WHERE E.Salary >= 25000)) AS DemDung_KhiDung_SemiJoin;
GO

-- b) Anti-Join (Ký hiệu sách: T1.x A= T2.y | Đại số quan hệ: ⋉ có gạch ngang trên)
--    + Dùng để khử lồng: NOT EXISTS, NOT IN, ALL.
--    + Cách hoạt động: Một dòng của T1 bị loại ngay khi khớp với bất kỳ giá trị nào của T2;
--      chỉ giữ lại dòng T1 không khớp với dòng nào của T2.
--    + Ví dụ Q(AJ): Đếm số nhân viên KHÔNG làm ở các phòng có mã bưu chính Zipcode = 30332.
--    + Bật Execution Plan (Ctrl+M): Xuất hiện toán tử "Left Anti Semi Join"
--    + Kết quả: Phòng 5 có Zipcode 30332 nên 4 nhân viên phòng 5 bị loại, còn lại đúng 3 nhân viên.
SELECT COUNT(*) AS SoNhanVien_Q_AJ
FROM dbo.EMPLOYEE E
WHERE E.Dno NOT IN (
    SELECT D.Dnumber
    FROM dbo.DEPARTMENT D
    WHERE D.Zipcode = 30332
);

--    Xem danh sách chi tiết 3 nhân viên được giữ lại sau phép Anti-Join:
SELECT E.Ssn, E.Fname, E.Lname, E.Dno, D.Dname, D.Zipcode
FROM dbo.EMPLOYEE E
INNER JOIN dbo.DEPARTMENT D ON E.Dno = D.Dnumber
WHERE E.Dno NOT IN (
    SELECT DEPARTMENT.Dnumber
    FROM dbo.DEPARTMENT
    WHERE Zipcode = 30332
);
GO


-- ##############################################################################
-- MỤC 18.2: CÁC THUẬT TOÁN SẮP XẾP NGOÀI (EXTERNAL SORTING)
-- ##############################################################################

-- ==============================================================================
-- 18.2.1 Các trường hợp truy vấn sử dụng thuật toán sắp xếp (Sort)
-- ==============================================================================

-- • Trường hợp 1 — ORDER BY: Kết quả truy vấn bắt buộc phải được sắp xếp -> Plan: "Sort"
SELECT Fname, Lname, Salary
FROM dbo.EMPLOYEE
ORDER BY Salary DESC;

-- • Trường hợp 2 — Loại bản trùng (DISTINCT): Sắp xếp để các dòng trùng nằm cạnh nhau rồi bỏ đi -> Plan: "Sort (Distinct)"
SELECT DISTINCT Dno
FROM dbo.EMPLOYEE;

-- • Trường hợp 3 — Phép hợp (UNION): Sắp xếp và trộn để loại bỏ dòng trùng giữa hai bảng -> Plan: "Sort (Distinct)"
SELECT Dno FROM dbo.EMPLOYEE WHERE Salary > 35000
UNION
SELECT Dnum FROM dbo.PROJECT;

-- • Trường hợp 4 — Sort-Merge Join: Sắp xếp hai bảng theo thuộc tính nối rồi trộn -> Plan: "Sort" + "Merge Join"
SELECT E.Fname, E.Lname, D.Dname
FROM dbo.EMPLOYEE E
INNER JOIN dbo.DEPARTMENT D ON E.Dno = D.Dnumber
OPTION (MERGE JOIN);
GO

-- ==============================================================================
-- 18.2.2 Tối ưu tránh sắp xếp khi cột cần sắp xếp ĐÃ CÓ CHỈ MỤC phù hợp
-- ==============================================================================
DROP INDEX IF EXISTS IX_Employee_Salary_Sort ON dbo.EMPLOYEE;
CREATE NONCLUSTERED INDEX IX_Employee_Salary_Sort ON dbo.EMPLOYEE(Salary);
GO

-- Bật Execution Plan (Ctrl+M): DBMS đọc trực tiếp theo thứ tự chỉ mục (Index Scan - Ordered: True),
-- hoàn toàn KHÔNG cần thực hiện toán tử Sort!
SELECT Ssn, Salary
FROM dbo.EMPLOYEE
ORDER BY Salary ASC;

-- Xóa chỉ mục tạm để chuẩn bị cho Mục 18.3
DROP INDEX IF EXISTS IX_Employee_Salary_Sort ON dbo.EMPLOYEE;
GO

-- ==============================================================================
-- 18.2.3 Chiến lược Sort-Merge (Hình 18.2) và Chi phí của thuật toán
--        Minh họa tính toán tự động ví dụ trong báo cáo: b = 1024 khối, n_B = 5 buffer
--        + Pha sắp xếp:    n_R = CEILING(b / n_B) = CEILING(1024 / 5) = 205 run
--        + Bậc trộn:       d_M = MIN(n_B - 1, n_R) = MIN(4, 205) = 4 (trộn 4 đường)
--        + Số lượt trộn:   CEILING(LOG_dM(n_R)) = CEILING(LOG_4(205)) = 4 lượt trộn
--        + Chi phí chuẩn:  (2 * b) + (2 * b * SoLuotTron) = 2048 + 8192 = 10.240 khối
--        + Trường hợp xấu nhất (n_B = 3 buffer -> d_M = 2): Chi phí = (2*b) + (2*b*CEILING(LOG_2(n_R)))
-- ==============================================================================
DECLARE @b FLOAT = 1024;
DECLARE @n_B FLOAT = 5;
DECLARE @n_R INT = CEILING(@b / @n_B);
DECLARE @d_M INT = IIF(@n_B - 1 < @n_R, CAST(@n_B - 1 AS INT), @n_R);
DECLARE @SoLuotTron INT = CEILING(LOG(@n_R) / LOG(@d_M));

SELECT *
FROM (VALUES
    (N'Pha sắp xếp',               N'n_R = CEILING(1024 / 5)',                         N'205 run (204 run 5 khối, run cuối 4 khối)'),
    (N'Bậc trộn',                  N'd_M = min(5 - 1, 205)',                           N'4 (trộn 4 đường)'),
    (N'Lượt trộn 1',               N'CEILING(205 / 4)',                                N'52 run'),
    (N'Lượt trộn 2',               N'CEILING(52 / 4)',                                 N'13 run'),
    (N'Lượt trộn 3',               N'CEILING(13 / 4)',                                 N'4 run'),
    (N'Lượt trộn 4',               N'CEILING(4 / 4)',                                  N'1 tệp đã sắp xếp (Hoàn tất sau 4 lượt trộn)'),
    (N'Tổng chi phí (n_B = 5)',    N'(2 * 1024) + (2 * 1024 * 4) = 2048 + 8192',       CAST(CAST((2 * @b) + (2 * @b * @SoLuotTron) AS INT) AS NVARCHAR(50)) + N' lần truy cập khối'),
    (N'Chi phí xấu nhất (n_B = 3)', N'd_M = 2, n_R = CEILING(1024/3) = 342 -> 9 lượt', CAST(CAST((2 * @b) + (2 * @b * CEILING(LOG(CEILING(@b / 3.0)) / LOG(2))) AS INT) AS NVARCHAR(50)) + N' lần truy cập khối')
) AS BangMinhHoaSortMerge([Giai đoạn], [Tính toán], [Kết quả]);
GO


-- ##############################################################################
-- MỤC 18.3: CÁC THUẬT TOÁN CHO PHÉP TOÁN SELECT (CHỌN)
-- ##############################################################################

-- ==============================================================================
-- Khởi tạo các Chỉ mục (Access Paths / Indexes) phục vụ minh họa S1 -> S10
-- ==============================================================================

-- • S5: Chỉ mục cụm (Clustering Index) trên cột không phải khóa chính Dno
--   Các bản ghi cùng phòng ban được gom lại và lưu vật lý sát nhau trên đĩa
DROP INDEX IF EXISTS CIX_Employee_Dno ON dbo.EMPLOYEE;
CREATE CLUSTERED INDEX CIX_Employee_Dno ON dbo.EMPLOYEE(Dno);

-- • S6: Chỉ mục phụ (Secondary Index - Cây B+ Tree) trên cột Salary
DROP INDEX IF EXISTS IX_Employee_Salary ON dbo.EMPLOYEE;
CREATE NONCLUSTERED INDEX IX_Employee_Salary ON dbo.EMPLOYEE(Salary);

-- • S7a: Chỉ mục cho cột có ít giá trị phân biệt Sex (Giả lập Bitmap Index)
DROP INDEX IF EXISTS IX_Employee_Sex ON dbo.EMPLOYEE;
CREATE NONCLUSTERED INDEX IX_Employee_Sex ON dbo.EMPLOYEE(Sex);

-- • S7b: Chỉ mục hàm (Functional Index) bằng Computed Column TotalIncome + Index
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
DROP INDEX IF EXISTS IX_Employee_TotalIncome ON dbo.EMPLOYEE;
IF COL_LENGTH('dbo.EMPLOYEE', 'TotalIncome') IS NULL
BEGIN
    ALTER TABLE dbo.EMPLOYEE
    ADD TotalIncome AS (Salary + ISNULL(Salary * Commission_pct, 0));
END
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
CREATE NONCLUSTERED INDEX IX_Employee_TotalIncome ON dbo.EMPLOYEE(TotalIncome);
GO

-- ==============================================================================
-- 18.3.1 Các lựa chọn cài đặt cho phép toán SELECT (S1 -> S7b)
-- ==============================================================================

-- • S1 — Tìm kiếm tuyến tính (Quét tệp / Vét cạn - Linear Search):
--   Cột Fname không có chỉ mục -> DBMS đọc từng khối đĩa và duyệt mọi bản ghi O(N).
SELECT * FROM dbo.EMPLOYEE WHERE Fname = N'John';

-- • S2 — Tìm kiếm nhị phân (Binary Search) & S3a — Sử dụng chỉ mục chính (Primary Index):
--   Tìm kiếm điều kiện bằng trên cột khóa chính Ssn -> Đi thẳng đến đích với độ phức tạp O(log N).
SELECT * FROM dbo.EMPLOYEE WHERE Ssn = '123456789';

-- • S3b — Sử dụng khóa băm (Hash Key):
--   Đưa khóa tìm kiếm Ssn = '123456789' qua hàm băm để tính ra ngay địa chỉ bucket vật lý với độ phức tạp O(1).
SELECT Ssn, Fname, Lname, ABS(CHECKSUM(Ssn)) % 10 AS [DiaChi_Bucket_Bam]
FROM dbo.EMPLOYEE
WHERE Ssn = '123456789';

-- • S4 — Sử dụng chỉ mục chính để truy xuất dải giá trị (>, <, >=, <=):
--   Nhảy đến điểm chốt Ssn > '333445555' nhờ chỉ mục chính rồi đọc tuần tự phần phía sau.
SELECT * FROM dbo.EMPLOYEE WHERE Ssn > '333445555';

-- • S5 — Sử dụng chỉ mục cụm (Clustering Index - CIX_Employee_Dno):
--   Nhảy đến khối đĩa đầu tiên của cụm phòng ban Dno = 5 và đọc liên tục các bản ghi trong cụm.
SELECT * FROM dbo.EMPLOYEE WHERE Dno = 5;

-- • S6 — Sử dụng chỉ mục phụ (Cây B+ Tree - IX_Employee_Salary):
--   Rớt xuống nút lá có Salary = 30000 rồi chạy dọc theo danh sách liên kết ngang của các nút lá đến 40000.
SELECT Ssn, Fname, Lname, Salary, Dno
FROM dbo.EMPLOYEE
WHERE Salary BETWEEN 30000 AND 40000;

-- • S7a — Sử dụng chỉ mục Bitmap (Giả lập trên cột ít giá trị Sex / Dno):
--   Thực hiện phép toán bit-level OR / AND giữa các chuỗi bit để xác định nhanh bản ghi thỏa mãn.
SELECT Ssn, Fname, Lname, Sex, Dno
FROM dbo.EMPLOYEE
WHERE Sex = 'F' OR Dno IN (4, 5);

-- • S7b — Sử dụng chỉ mục hàm (Functional Index - IX_Employee_TotalIncome):
--   So sánh trực tiếp trên cây chỉ mục hàm TotalIncome đã tính sẵn, tiết kiệm thời gian tính toán CPU.
SELECT Fname, Lname, Salary, Commission_pct, TotalIncome
FROM dbo.EMPLOYEE
WHERE TotalIncome > 35000;
GO

-- ==============================================================================
-- 18.3.2 Các phương pháp tìm kiếm cho Phép chọn Hội (Conjunctive Selection - AND: S8, S9, S10)
-- ==============================================================================

-- • S8 — Phép chọn hội sử dụng một chỉ mục cá nhân (Individual Index):
--   Sử dụng chỉ mục trên Ssn để lấy bản ghi trước, sau đó kiểm tra điều kiện Fname = 'John' còn lại.
SELECT * FROM dbo.EMPLOYEE
WHERE Ssn = '123456789' AND Fname = N'John';

-- • S9 — Phép chọn hội sử dụng chỉ mục phức hợp (Composite Index):
--   Tận dụng trực tiếp chỉ mục khóa phức hợp (Essn, Pno) của bảng WORKS_ON khi cả hai cột đều so sánh bằng.
SELECT * FROM dbo.WORKS_ON
WHERE Essn = '123456789' AND Pno = 1;

-- • S10 — Phép chọn hội bằng phép giao của các con trỏ bản ghi (Intersection of Record Pointers):
--   Truy xuất tập con trỏ từ CIX_Employee_Dno (Dno = 5) và tập con trỏ từ IX_Employee_Salary (Salary > 30000),
--   sau đó lấy phép giao (intersection) để thu được các bản ghi thỏa mãn toàn bộ điều kiện hội.
SELECT Ssn, Fname, Lname, Dno, Salary
FROM dbo.EMPLOYEE
WHERE Dno = 5 AND Salary > 30000;
GO

-- ==============================================================================
-- 18.3.3 Phương pháp tìm kiếm cho Phép chọn Tuyển (Disjunctive Selection - OR)
-- ==============================================================================

-- • Ví dụ OP4' trong báo cáo: σ Dno=5 OR Salary > 30000 OR Sex ='F' (EMPLOYEE)
--   Khi MỌI điều kiện đơn trong phép tuyển đều có đường dẫn truy cập (Dno, Salary, Sex đều có Index),
--   DBMS tối ưu bằng cách lấy hợp (UNION) các tập ID bản ghi của từng điều kiện và loại bỏ bản sao.
SELECT Ssn, Fname, Lname, Dno, Salary, Sex
FROM dbo.EMPLOYEE
WHERE Dno = 5 OR Salary > 30000 OR Sex = 'F';

-- • Trường hợp có 1 điều kiện KHÔNG có đường dẫn truy cập (Fname = 'John'):
--   Buộc phải dùng phương pháp tìm kiếm tuyến tính vét cạn (S1) trên toàn bảng.
SELECT Ssn, Fname, Lname, Dno, Salary
FROM dbo.EMPLOYEE
WHERE Dno = 5 OR Fname = N'John';
GO

-- ==============================================================================
-- 18.3.4 Ước lượng Độ chọn lọc (Selectivity - sl) của một điều kiện từ Database Catalog
--   + Thông tin trong Database Catalog: |r(R)|, b_R, NDV(A, R), max(A, R), min(A, R)
--   + Độ chọn lọc sl (0 <= sl <= 1):
--     - Điều kiện bằng trên thuộc tính khóa (Ssn):            sl = 1 / |r(R)|
--     - Điều kiện bằng trên thuộc tính không khóa (Dno, Sex): sl = 1 / i = 1 / NDV(A, R)
--     - Truy vấn dải A >= v (giả sử phân bố đều):             sl = (max(A, R) - v) / (max(A, R) - min(A, R))
-- ==============================================================================
SELECT
    COUNT(*)                                                              AS [LucLuong_r_R],
    (SELECT SUM(in_row_data_page_count)
     FROM sys.dm_db_partition_stats
     WHERE object_id = OBJECT_ID(N'dbo.EMPLOYEE') AND index_id IN (0,1))  AS [SoKhoiDia_b_R],
    COUNT(DISTINCT Dno)                                                   AS [NDV_Dno],
    COUNT(DISTINCT Sex)                                                   AS [NDV_Sex],
    MIN(Salary)                                                           AS [min_Salary],
    MAX(Salary)                                                           AS [max_Salary],
    CAST(1.0 / COUNT(*) AS DECIMAL(10, 4))                                AS [sl_SoSanhBang_TrenKhoa_Ssn],
    CAST(1.0 / COUNT(DISTINCT Dno) AS DECIMAL(10, 4))                     AS [sl_SoSanhBang_KhongKhoa_Dno],
    CAST((MAX(Salary) - 30000.0) / (MAX(Salary) - MIN(Salary)) AS DECIMAL(10, 4)) AS [sl_TruyVanDai_Salary_Ge_30000]
FROM dbo.EMPLOYEE;
GO


-- ##############################################################################
-- MỤC 18.4: CÁC THUẬT TOÁN CHO PHÉP TOÁN JOIN (NỐI)
-- ##############################################################################

-- ==============================================================================
-- 18.4.1 Các phương pháp cài đặt phép JOIN (J1, J2, J3, J4) trên OP6
--        OP6: EMPLOYEE ⋈ Dno=Dnumber DEPARTMENT (Cùng kết quả, khác thuật toán vật lý)
-- ==============================================================================

-- • J1 — Nested-loop join (Vòng lặp lồng nhau) -> Toán tử "Nested Loops"
SELECT E.Ssn, E.Fname, E.Lname, D.Dname
FROM dbo.EMPLOYEE AS E
INNER JOIN dbo.DEPARTMENT AS D ON E.Dno = D.Dnumber
OPTION (LOOP JOIN);

-- • J2 — Index-based nested-loop join (Vòng lặp dựa trên chỉ mục CIX_Employee_Dno)
SELECT D.Dnumber, D.Dname, E.Ssn, E.Fname, E.Lname
FROM dbo.DEPARTMENT AS D
INNER JOIN dbo.EMPLOYEE AS E WITH (INDEX(CIX_Employee_Dno)) ON D.Dnumber = E.Dno
OPTION (LOOP JOIN, FORCE ORDER);

-- • J3 — Sort-merge join (Nối trộn sắp xếp) -> Toán tử "Merge Join"
SELECT E.Ssn, E.Fname, E.Lname, D.Dname
FROM dbo.EMPLOYEE AS E
INNER JOIN dbo.DEPARTMENT AS D ON E.Dno = D.Dnumber
OPTION (MERGE JOIN);

-- • J4 — Partition-hash join (Nối băm phân hoạch) -> Toán tử "Hash Match (Inner Join)"
SELECT E.Ssn, E.Fname, E.Lname, D.Dname
FROM dbo.EMPLOYEE AS E
INNER JOIN dbo.DEPARTMENT AS D ON E.Dno = D.Dnumber
OPTION (HASH JOIN);
GO

-- ==============================================================================
-- 18.4.2 Bộ đệm, việc chọn tệp vòng ngoài (J1) và so sánh J1 vs J4 trên dữ liệu lớn JOINDEMO
--        + JOINDEMO.DEPARTMENT : 50 dòng
--        + JOINDEMO.EMPLOYEE   : 100.000 dòng
-- ==============================================================================

-- Kiểm tra số bản ghi (r_E, r_D) và số khối đĩa/trang (b_E, b_D) của hai bảng trong JOINDEMO:
SELECT
    OBJECT_NAME(object_id)      AS [Bang_JOINDEMO],
    SUM(row_count)              AS [SoBanGhi_r],
    SUM(in_row_data_page_count) AS [SoKhoiDia_b]
FROM sys.dm_db_partition_stats
WHERE object_id IN (OBJECT_ID(N'JOINDEMO.EMPLOYEE'), OBJECT_ID(N'JOINDEMO.DEPARTMENT'))
  AND index_id IN (0, 1)
GROUP BY object_id;
GO

-- Bật thống kê I/O và thời gian (Quan sát tab Messages để so sánh Logical Reads & CPU Time)
SET STATISTICS IO ON;
SET STATISTICS TIME ON;
GO

-- [1] J1 – Nested-loop join trên dữ liệu lớn (không có chỉ mục -> quét lặp lại bảng trong rất tốn I/O)
SELECT COUNT(*) AS TongSoDong_J1_NestedLoop
FROM JOINDEMO.EMPLOYEE AS E
INNER JOIN JOINDEMO.DEPARTMENT AS D ON E.Dno = D.Dnumber
OPTION (LOOP JOIN);

-- [2] J4 – Hash join trên dữ liệu lớn (mỗi tệp chỉ quét đúng 1 lần -> cực kỳ tiết kiệm I/O)
SELECT COUNT(*) AS TongSoDong_J4_HashJoin
FROM JOINDEMO.EMPLOYEE AS E
INNER JOIN JOINDEMO.DEPARTMENT AS D ON E.Dno = D.Dnumber
OPTION (HASH JOIN);
GO

SET STATISTICS IO OFF;
SET STATISTICS TIME OFF;
GO

-- ==============================================================================
-- 18.4.3 Join selection factor (J2) và chi phí của J3 trên OP7
--        OP7: DEPARTMENT ⋈ Mgr_ssn=Ssn EMPLOYEE
-- ==============================================================================

-- [1] Tính Join Selection Factor (tỷ lệ bản ghi thực sự tham gia nối) của hai bảng:
--     + DEPARTMENT = 1.0 (50/50 phòng ban đều có đúng 1 trưởng phòng)
--     + EMPLOYEE   = 0.0005 (chỉ 50/100.000 nhân viên là trưởng phòng; trong sách là 50/6.000 ≈ 0,008)
SELECT
    CAST((SELECT COUNT(*) FROM JOINDEMO.DEPARTMENT AS D
          WHERE EXISTS (SELECT 1 FROM JOINDEMO.EMPLOYEE AS E WHERE E.Ssn = D.Mgr_ssn)) AS FLOAT)
      / (SELECT COUNT(*) FROM JOINDEMO.DEPARTMENT) AS [jsf_DEPARTMENT],
    CAST((SELECT COUNT(*) FROM JOINDEMO.EMPLOYEE AS E
          WHERE EXISTS (SELECT 1 FROM JOINDEMO.DEPARTMENT AS D WHERE D.Mgr_ssn = E.Ssn)) AS FLOAT)
      / (SELECT COUNT(*) FROM JOINDEMO.EMPLOYEE)   AS [jsf_EMPLOYEE];
GO

-- [2] Tạo chỉ mục phụ trên hai thuộc tính nối (Ssn và Mgr_ssn) để thực nghiệm J2:
DROP INDEX IF EXISTS IX_E_Ssn ON JOINDEMO.EMPLOYEE;
DROP INDEX IF EXISTS IX_D_Mgr ON JOINDEMO.DEPARTMENT;
CREATE NONCLUSTERED INDEX IX_E_Ssn ON JOINDEMO.EMPLOYEE (Ssn);
CREATE NONCLUSTERED INDEX IX_D_Mgr ON JOINDEMO.DEPARTMENT (Mgr_ssn);
GO

SET STATISTICS IO ON;
SET STATISTICS TIME ON;
GO

-- • Phương án 1 (Tối ưu — Duyệt DEPARTMENT 50 dòng làm vòng ngoài, tra chỉ mục Ssn của EMPLOYEE):
--   Chỉ cần 50 lần tra chỉ mục (trong sách: 260 khối; thực tế Logical reads cực thấp!)
SELECT D.Dname, E.Fname, E.Lname
FROM JOINDEMO.DEPARTMENT AS D
INNER JOIN JOINDEMO.EMPLOYEE AS E ON D.Mgr_ssn = E.Ssn
OPTION (LOOP JOIN, FORCE ORDER);

-- • Phương án 2 (Tốn kém — Duyệt EMPLOYEE 100.000 dòng làm vòng ngoài, tra chỉ mục Mgr_ssn của DEPARTMENT):
--   Phải tra chỉ mục 100.000 lần mà 99.950 lần không khớp (trong sách: 20.000 khối; thực tế Logical reads rất lớn!)
SELECT D.Dname, E.Fname, E.Lname
FROM JOINDEMO.EMPLOYEE AS E
INNER JOIN JOINDEMO.DEPARTMENT AS D ON D.Mgr_ssn = E.Ssn
OPTION (LOOP JOIN, FORCE ORDER);
GO

SET STATISTICS IO OFF;
SET STATISTICS TIME OFF;
GO

-- Xóa chỉ mục trên JOINDEMO để giữ nguyên trạng thái Heap ban đầu nếu chạy lại 18.4.2
DROP INDEX IF EXISTS IX_E_Ssn ON JOINDEMO.EMPLOYEE;
DROP INDEX IF EXISTS IX_D_Mgr ON JOINDEMO.DEPARTMENT;
GO

-- ==============================================================================
-- 18.4.4 Partition-hash join, 18.4.5 Hybrid hash-join, Liên hệ 18.3 - 18.4
--        và Bảng tổng kết chi phí (OP6, OP7; chưa tính chi phí ghi kết quả b_RES)
-- ==============================================================================
SELECT *
FROM (VALUES
    (N'J1: EMPLOYEE làm vòng ngoài (OP6)',   N'b_E + CEILING(b_E / (n_B - 2)) * b_D = 2000 + 400 * 10', 6000),
    (N'J1: DEPARTMENT làm vòng ngoài (OP6)', N'b_D + CEILING(b_D / (n_B - 2)) * b_E = 10 + 2 * 2000',   4010),
    (N'J2: Duyệt EMPLOYEE (OP7, x = 2)',     N'b_E + r_E * (x + 1) = 2000 + 6000 * 3',                  20000),
    (N'J2: Duyệt DEPARTMENT (OP7, x = 4)',   N'b_D + r_D * (x + 1) = 10 + 50 * 5',                      260),
    (N'J3: Hai tệp đã sắp xếp',              N'b_E + b_D = 2000 + 10',                                  2010),
    (N'J4: Tệp nhỏ vừa bộ nhớ (n_B > b_R+2)', N'b_D + b_E = 10 + 2000',                                 2010),
    (N'J4: Partition-hash tổng quát',        N'3 * (b_R + b_S) = 3 * 2010',                             6030)
) AS BangTongKetChiPhi_18_4([Tình huống], [Công thức (với r_E=6000, b_E=2000, r_D=50, b_D=10, n_B=7)], [Kết quả (số khối đĩa)]);
GO


-- ##############################################################################
-- MỤC 18.5: CÁC THUẬT TOÁN CHO PHÉP PROJECT VÀ CÁC PHÉP TOÁN TẬP HỢP
-- ##############################################################################

-- ==============================================================================
-- 18.5.1 Phép chiếu (PROJECT) và Khử trùng lặp (Duplicate Elimination)
-- ==============================================================================

-- • Trường hợp 1 (Danh sách chiếu chứa Khóa Ssn của quan hệ R):
--   Không cần khử trùng lặp, số dòng kết quả bằng đúng số dòng của bảng gốc.
SELECT Ssn, Salary
FROM dbo.EMPLOYEE;

-- • Trường hợp 2a (Trong SQL thực tế — Mặc định trả về đa tập hợp Multiset/Bag):
--   Giữ nguyên các dòng trùng lặp (Mức lương 25000.00 xuất hiện 2 lần).
SELECT Salary
FROM dbo.EMPLOYEE;

-- • Trường hợp 2b (Danh sách chiếu không chứa khóa và có từ khóa DISTINCT):
--   Bắt buộc khử trùng lặp bằng Sắp xếp (Sorting) hoặc Băm (Hashing).
SELECT DISTINCT Salary
FROM dbo.EMPLOYEE;
GO

-- ==============================================================================
-- 18.5.2 Hiện thực các phép toán tập hợp (Set Operations: UNION, INTERSECT, EXCEPT, CARTESIAN PRODUCT)
-- ==============================================================================

-- (1) Phép HỢP (UNION: R ∪ S):
--     Gộp danh sách mã phòng từ EMPLOYEE và DEPARTMENT và loại bỏ dòng trùng -> Trả về 1, 4, 5
SELECT Dno AS MaPhong FROM dbo.EMPLOYEE
UNION
SELECT Dnumber AS MaPhong FROM dbo.DEPARTMENT;

-- (2) Phép GIAO (INTERSECT: R ∩ S):
--     Tìm các mã phòng xuất hiện ở cả hai bảng EMPLOYEE và DEPARTMENT -> Trả về 1, 4, 5
SELECT Dno AS MaPhong FROM dbo.EMPLOYEE
INTERSECT
SELECT Dnumber AS MaPhong FROM dbo.DEPARTMENT;

-- (3) Phép HIỆU (SET DIFFERENCE - EXCEPT / MINUS: R − S):
--     Tìm mã phòng có trong DEPARTMENT nhưng không có nhân viên nào trong EMPLOYEE -> Trả về rỗng (0 dòng)
SELECT Dnumber AS MaPhong FROM dbo.DEPARTMENT
EXCEPT
SELECT Dno AS MaPhong FROM dbo.EMPLOYEE;

--     Minh họa phép HIỆU trên DEPARTMENT_PARALLEL (5 phòng) trừ DEPARTMENT (3 phòng) -> Trả về phòng 2 và 3:
SELECT Dnumber AS MaPhong FROM dbo.DEPARTMENT_PARALLEL
EXCEPT
SELECT Dno AS MaPhong FROM dbo.EMPLOYEE;

-- (4) Tích Descartes (CARTESIAN PRODUCT: R × S):
--     Kết hợp mọi bản ghi giữa R (7 nhân viên) và S (3 phòng ban) -> 7 x 3 = 21 dòng (Bộ tối ưu luôn tìm cách tránh!)
SELECT E.Fname, E.Lname, D.Dnumber, D.Dname
FROM dbo.EMPLOYEE E
CROSS JOIN dbo.DEPARTMENT D;

-- (5) So sánh 2 chiến lược hiện thực phép toán tập hợp (Chiến lược Sort-Merge vs Chiến lược Hashing):
SELECT Dno FROM dbo.EMPLOYEE UNION SELECT Dnumber FROM dbo.DEPARTMENT OPTION (MERGE UNION);
SELECT Dno FROM dbo.EMPLOYEE UNION SELECT Dnumber FROM dbo.DEPARTMENT OPTION (HASH UNION);
GO

-- ==============================================================================
-- 18.5.3 Sử dụng Anti-Join cho phép hiệu và Xử lý Đa tập hợp (Mục 18.5.1)
-- ==============================================================================

-- • Chuyển đổi toán tử MINUS / EXCEPT thành toán tử Anti-Join (A= / NOT EXISTS):
--   Ví dụ trong báo cáo: SELECT Dnumber FROM DEPARTMENT MINUS SELECT Dno FROM EMPLOYEE;
--   Một dòng của bảng trái bị loại bỏ ngay khi tìm thấy bất kỳ dòng nào khớp ở bảng phải:
SELECT DISTINCT D.Dnumber, D.Dname
FROM dbo.DEPARTMENT D
WHERE NOT EXISTS (
    SELECT 1
    FROM dbo.EMPLOYEE E
    WHERE E.Dno = D.Dnumber
);

-- • Đa tập hợp (Multiset/Bag — UNION ALL, INTERSECT ALL, EXCEPT ALL):
--   + UNION ALL giữ nguyên mọi dòng trùng lặp:
SELECT Dno AS MaPhong FROM dbo.EMPLOYEE
UNION ALL
SELECT Dnumber AS MaPhong FROM dbo.DEPARTMENT;

--   + INTERSECT ALL được ánh xạ thành toán tử Semi-Join (S= / EXISTS) để bảo toàn
--     số lần xuất hiện của các dòng từ quan hệ ngoài (EMPLOYEE):
SELECT E.Dno
FROM dbo.EMPLOYEE E
WHERE EXISTS (
    SELECT 1
    FROM dbo.PROJECT P
    WHERE P.Dnum = E.Dno
);
GO


-- ##############################################################################
-- MỤC 18.6: CÁC PHÉP TOÁN TỔNG HỢP VÀ CÁC LOẠI PHÉP JOIN KHÁC NHAU
-- ##############################################################################

-- ==============================================================================
-- 18.6.1 Các phép toán tổng hợp (Aggregate Operations: MIN, MAX, COUNT, SUM, AVG)
-- ==============================================================================

-- [1.1] Tính toán trên toàn bộ bảng (Quét toàn bảng Table Scan vs Sử dụng chỉ mục Index-based):
--       + MAX(Salary): Đi theo con trỏ ngoài cùng bên phải trên cây B+-Tree IX_Employee_Salary đến nút lá cuối cùng
SELECT MAX(Salary) AS Max_Salary FROM dbo.EMPLOYEE;

--       + MIN(Salary): Đi theo con trỏ ngoài cùng bên trái trên cây B+-Tree IX_Employee_Salary đến nút lá đầu tiên
SELECT MIN(Salary) AS Min_Salary FROM dbo.EMPLOYEE;

--       + COUNT(*): Đếm tổng số bản ghi hiện có
SELECT COUNT(*) AS Total_Employees FROM dbo.EMPLOYEE;

--       + SUM / AVERAGE: Tính trực tiếp trên Dense Index IX_Employee_Salary mà không cần đọc bảng dữ liệu chính
SELECT SUM(Salary) AS Sum_Salary, AVG(Salary) AS Avg_Salary FROM dbo.EMPLOYEE;
GO

-- [1.2] Xử lý mệnh đề gom nhóm (GROUP BY):
--       Ví dụ trong báo cáo: SELECT Dno, AVG(Salary) FROM EMPLOYEE GROUP BY Dno;

--       • Kỹ thuật 1 — Chỉ mục gom cụm (Clustering Index CIX_Employee_Dno):
--         Dữ liệu trên đĩa đã được gom cụm vật lý sẵn theo Dno -> Chỉ việc tính trực tiếp (Stream Aggregate) không cần phân nhóm lại!
SELECT Dno, AVG(Salary) AS Avg_Salary
FROM dbo.EMPLOYEE
GROUP BY Dno
OPTION (ORDER GROUP);

--       • Kỹ thuật 2 — Sắp xếp (Sorting):
--         Sắp xếp bảng theo thuộc tính gom nhóm chưa có thứ tự vật lý (Age) để các dòng cùng nhóm nằm kề nhau rồi quét tính.
SELECT Age, COUNT(*) AS SoNhanVien, AVG(Salary) AS Avg_Salary
FROM dbo.EMPLOYEE
GROUP BY Age
OPTION (ORDER GROUP);

--       • Kỹ thuật 3 — Băm (Hashing):
--         Băm các dòng theo thuộc tính gom nhóm (Dno) vào các bucket trong bộ nhớ RAM (Hash Match Aggregate).
SELECT Dno, AVG(Salary) AS Avg_Salary
FROM dbo.EMPLOYEE
GROUP BY Dno
OPTION (HASH GROUP);
GO

-- ==============================================================================
-- 18.6.2 Hiện thực các loại phép JOIN khác nhau (Different Types of JOINs)
-- ==============================================================================

-- [2.1] Phép kết ngoài: Outer Joins (LEFT, RIGHT, FULL OUTER JOIN)
--       Câu truy vấn trong báo cáo: Giữ lại các bộ dữ liệu không tìm thấy đối tác ghép đôi và đệm giá trị NULL.
SELECT E.Lname, E.Fname, D.Dname
FROM (dbo.EMPLOYEE E LEFT OUTER JOIN dbo.DEPARTMENT D ON E.Dno = D.Dnumber);

--       Minh họa RIGHT OUTER JOIN (Chuyển thành Left Outer Join bằng cách đổi vị trí 2 bảng;
--       Phòng 2 và Phòng 3 trong DEPARTMENT_PARALLEL chưa có nhân viên trong dbo.EMPLOYEE sẽ mang giá trị NULL):
SELECT E.Lname, E.Fname, DP.Dnumber, DP.Dname
FROM dbo.EMPLOYEE E
RIGHT OUTER JOIN dbo.DEPARTMENT_PARALLEL DP ON E.Dno = DP.Dnumber;

--       Minh họa FULL OUTER JOIN (Kết hợp Inner Join và đệm NULL cho cả hai bên):
SELECT E.Lname, E.Fname, DP.Dnumber, DP.Dname
FROM dbo.EMPLOYEE E
FULL OUTER JOIN dbo.DEPARTMENT_PARALLEL DP ON E.Dno = DP.Dnumber;
GO

-- [2.2] Semi-Join (S=) và Anti-Join (A=) với cơ chế dừng sớm (Early Out):
--       + Semi-Join (IN / EXISTS): Dừng quét ngay khi tìm thấy kết quả khớp đầu tiên và chọn dòng ngoài
SELECT D.Dnumber, D.Dname
FROM dbo.DEPARTMENT D
WHERE EXISTS (SELECT 1 FROM dbo.EMPLOYEE E WHERE E.Dno = D.Dnumber);

--       + Anti-Join (NOT IN / NOT EXISTS): Dừng quét ngay khi tìm thấy kết quả khớp đầu tiên và loại bỏ dòng ngoài
SELECT DP.Dnumber, DP.Dname
FROM dbo.DEPARTMENT_PARALLEL DP
WHERE NOT EXISTS (SELECT 1 FROM dbo.EMPLOYEE E WHERE E.Dno = DP.Dnumber);
GO

-- [2.3] Non-Equi-Join (Theta-Join: điều kiện <, >, <=, >=, !=)
--       Áp dụng được Nested-loop và Sort-merge, nhưng NGOẠI LỆ BẮT BUỘC: KHÔNG THỂ DÙNG THUẬT TOÁN BĂM (Hash Join).
SELECT E.Lname, E.Salary, D.Dname
FROM dbo.EMPLOYEE E
INNER JOIN dbo.DEPARTMENT D ON E.Salary > (D.Dnumber * 7000);
GO


-- ##############################################################################
-- MỤC 18.7: KẾT HỢP CÁC PHÉP TOÁN BẰNG KỸ THUẬT ĐƯỜNG ỐNG (PIPELINING)
-- ##############################################################################

-- ==============================================================================
-- 18.7.1 Đánh giá vật chất hóa (Materialized Evaluation) vs Kỹ thuật đường ống (Pipelining)
-- ==============================================================================

-- • [A] Đánh giá vật chất hóa (Materialized Evaluation):
--   Mỗi phép toán chạy xong phải ghi toàn bộ kết quả tạm thời xuống đĩa (tempdb),
--   phép toán tiếp theo đọc lại tệp tạm lên -> Chi phí I/O đĩa lớn và độ trễ phản hồi cao.
DROP TABLE IF EXISTS #Temp_Step1_Select;
DROP TABLE IF EXISTS #Temp_Step2_Join;

-- Toán tử 1 (SELECT) -> Ghi kết quả ra bảng tạm #Temp_Step1_Select trên đĩa:
SELECT Ssn, Fname, Lname, Salary, Dno
INTO #Temp_Step1_Select
FROM dbo.EMPLOYEE
WHERE Dno = 5 AND Salary > 20000;

-- Toán tử 2 (JOIN) -> Đọc #Temp_Step1_Select lên, nối với DEPARTMENT rồi lại ghi ra #Temp_Step2_Join trên đĩa:
SELECT T1.Fname, T1.Lname, T1.Salary, D.Dname
INTO #Temp_Step2_Join
FROM #Temp_Step1_Select T1
INNER JOIN dbo.DEPARTMENT D ON T1.Dno = D.Dnumber;

-- Toán tử 3 (PROJECT) -> Đọc #Temp_Step2_Join từ đĩa lên để chiếu và xuất kết quả:
SELECT Fname + N' ' + Lname AS FullName, Dname, Salary * 1.1 AS ProjectedSalary
FROM #Temp_Step2_Join;

DROP TABLE IF EXISTS #Temp_Step1_Select;
DROP TABLE IF EXISTS #Temp_Step2_Join;
GO

-- • [B] Kỹ thuật đường ống (Pipelining / Stream-based processing) & Giao diện Iterator:
--   Kết hợp SELECT -> JOIN -> PROJECT thành một luồng (stream) duy nhất trong bộ nhớ RAM.
--   Mỗi toán tử vật lý là một Iterator với 3 phương thức:
--     1. Open():     Khởi tạo toán tử và cấp phát bộ đệm từ gốc xuống lá.
--     2. Get_Next(): Truyền từng bộ dữ liệu (one tuple at a time) trực tiếp làm đầu vào cho phép toán trên (Zero Disk I/O!).
--     3. Close():    Giải phóng toàn bộ tài nguyên khi hết dữ liệu (EOF/NULL).
SELECT
    E.Fname + N' ' + E.Lname AS FullName,
    D.Dname,
    E.Salary * 1.1 AS ProjectedSalary
FROM dbo.EMPLOYEE E
INNER JOIN dbo.DEPARTMENT D ON E.Dno = D.Dnumber
WHERE E.Dno = 5 AND E.Salary > 20000;
GO

-- ==============================================================================
-- 18.7.2 Khi nào Pipelining phát huy hiệu quả và khi nào bị chặn (Pipeline Breakers)
-- ==============================================================================

-- • Đường ống thông suốt (Non-blocking Streaming):
--   Toán tử SELECT và PROJECT (không có DISTINCT) xử lý hoàn toàn từng bộ dữ liệu ngay khi vừa nhận được.
SELECT Fname + N' ' + Lname AS FullName, Salary * 1.1 AS ProjectedSalary
FROM dbo.EMPLOYEE
WHERE Dno = 5 AND Salary > 20000;

-- • Toán tử chặn đường ống (Pipeline Breaker / Blocking Operator):
--   Khi gặp phép sắp xếp SORT (ORDER BY) hoặc hàm tổng hợp AGGREGATE không có chỉ mục,
--   phương thức Open() phải đọc và tiêu thụ HẾT toàn bộ đầu vào (quan hệ vật chất hóa)
--   trước khi Get_Next() có thể sinh ra dòng kết quả đầu tiên!
SELECT Fname + N' ' + Lname AS FullName, Salary * 1.1 AS ProjectedSalary
FROM dbo.EMPLOYEE
WHERE Dno = 5 AND Salary > 20000
ORDER BY ProjectedSalary DESC;
GO


-- ##############################################################################
-- MỤC 18.8: CÁC THUẬT TOÁN SONG SONG CHO XỬ LÝ TRUY VẤN (PARALLEL ALGORITHMS)
-- ##############################################################################

-- ==============================================================================
-- 18.8.1 Song song hóa mức toán tử (Operator-Level Parallelism)
-- ==============================================================================

-- [A] Phân vùng ngang dữ liệu (Horizontal Partitioning: Round-Robin, Range, Hash):
--     Kiểm tra sự phân bố của 14 nhân viên trong bảng EMPLOYEE_PARALLEL theo 3 khoảng Lương (Range Partitioning):
--     Partition 1: <= 25.000 | Partition 2: 25.001 - 38.000 | Partition 3: > 38.000
SELECT
    $PARTITION.pf_SalaryRange(Salary) AS [PartitionNumber],
    MIN(Salary)                       AS [MinSalary],
    MAX(Salary)                       AS [MaxSalary],
    COUNT(*)                          AS [SoLuongBanGhi]
FROM dbo.EMPLOYEE_PARALLEL
GROUP BY $PARTITION.pf_SalaryRange(Salary)
ORDER BY [PartitionNumber];

--     So sánh trực quan 3 phương pháp phân vùng ngang trên từng bộ dữ liệu (i):
--       + Round-robin partitioning: (i mod n)
--       + Range partitioning:       Vector khoảng lương (25000, 38000)
--       + Hash partitioning:        h(i)
SELECT
    Ssn, Fname, Lname, Age, Salary,
    (ROW_NUMBER() OVER (ORDER BY Ssn) - 1) % 3 + 1 AS [RoundRobin_Partition],
    $PARTITION.pf_SalaryRange(Salary)              AS [Range_Partition],
    ABS(CHECKSUM(Ssn)) % 3 + 1                     AS [Hash_Partition]
FROM dbo.EMPLOYEE_PARALLEL;
GO

-- [B] Thiết kế thuật toán song song cho 6 phép toán riêng lẻ:

-- • 1. Phép sắp xếp song song (Parallel Sorting):
--   Mỗi phân vùng được sắp xếp riêng biệt một cách song song rồi nối kết quả lại (Concatenate / Gather Streams).
SELECT Ssn, Fname, Lname, Salary, Dno
FROM dbo.EMPLOYEE_PARALLEL
ORDER BY Salary ASC
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);

-- • 2. Phép chọn song song (Parallel Selection & Partition Elimination):
--   Điều kiện khoảng (30000 <= Salary <= 40000) chỉ giao với Partition 2 và Partition 3,
--   hệ thống loại bỏ hoàn toàn Partition 1 (<= 25000) và chỉ quét song song các phân vùng liên quan.
SELECT *
FROM dbo.EMPLOYEE_PARALLEL
WHERE Salary BETWEEN 30000 AND 40000
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);

-- • 3. Phép chiếu và Loại bỏ bản sao song song (Parallel Projection & Duplicate Elimination):
SELECT DISTINCT Dno
FROM dbo.EMPLOYEE_PARALLEL
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);

-- • 4. Phép kết nối song song (Parallel Join):
--   + 4a & 4c. Phép nối phân vùng dựa trên đẳng thức & Nối băm phân vùng song song (Parallel Partitioned Hash Join):
--     Chia các quan hệ R (EMPLOYEE_PARALLEL) và S (DEPARTMENT_PARALLEL) bằng hàm băm h1 trên khóa nối (Dno = Dnumber)
--     tới các bộ xử lý, sau đó băm cục bộ bằng h2 và nối độc lập tại từng luồng xử lý.
SELECT E.Ssn, E.Fname, E.Lname, E.Salary, D.Dname
FROM dbo.EMPLOYEE_PARALLEL E
INNER HASH JOIN dbo.DEPARTMENT_PARALLEL D ON E.Dno = D.Dnumber
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);

--   + 4b. Phép nối bất đẳng thức với phân vùng và nhân bản (Inequality Join with Partitioning & Replication):
--     Trường hợp bất đối xứng (Asymmetric case): Phân vùng bảng lớn EMPLOYEE_PARALLEL (R)
--     và nhân bản (replicate) bảng nhỏ DEPARTMENT_PARALLEL (S) tới tất cả các luồng xử lý.
SELECT E.Ssn, E.Fname, E.Salary, D.Dnumber, D.Dname
FROM dbo.EMPLOYEE_PARALLEL E
INNER JOIN dbo.DEPARTMENT_PARALLEL D ON E.Salary > (D.Dnumber * 10000)
OPTION (LOOP JOIN, USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);

-- • 5. Phép gom nhóm và tính hàm tổng hợp song song (Parallel Aggregation):
--   Phân vùng dữ liệu theo thuộc tính gom nhóm (Dno) và tính COUNT, AVG, MAX cục bộ tại mỗi luồng xử lý.
SELECT
    Dno,
    COUNT(*)    AS SoNhanVien,
    AVG(Salary) AS LuongTrungBinh,
    MAX(Salary) AS LuongCaoNhat
FROM dbo.EMPLOYEE_PARALLEL
GROUP BY Dno
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);

-- • 6. Các phép toán tập hợp song song (Parallel Set Operations: UNION / INTERSECT / EXCEPT):
SELECT Ssn, Fname, Lname FROM dbo.EMPLOYEE_PARALLEL WHERE Dno = 5
UNION
SELECT Ssn, Fname, Lname FROM dbo.EMPLOYEE_PARALLEL WHERE Salary >= 40000
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);
GO

-- ==============================================================================
-- 18.8.2 Song song hóa nội bộ truy vấn (Intraquery Parallelism)
--        Mô hình hóa kế hoạch thực thi dưới dạng cây toán tử (Operator Tree):
--          + Kết hợp thuật toán song song tại mỗi nút (Repartition Streams)
--          + Song song hóa các nhánh toán tử độc lập (Independent Operator Parallelism)
--          + Song song hóa dạng đường ống (Pipelined Parallelism) vs Toán tử chặn (Blocking Operator)
-- ==============================================================================
SELECT
    D.Dnumber,
    D.Dname,
    Nhanh1_Emp.SoNhanVien,
    Nhanh1_Emp.LuongTrungBinh,
    ISNULL(Nhanh2_Proj.SoDuAn, 0) AS SoDuAn
FROM dbo.DEPARTMENT_PARALLEL D
INNER JOIN (
    -- Nhánh 1: Gom nhóm song song trên EMPLOYEE_PARALLEL
    SELECT Dno, COUNT(*) AS SoNhanVien, AVG(Salary) AS LuongTrungBinh
    FROM dbo.EMPLOYEE_PARALLEL
    GROUP BY Dno
) AS Nhanh1_Emp ON D.Dnumber = Nhanh1_Emp.Dno
LEFT JOIN (
    -- Nhánh 2 (Độc lập dữ liệu với Nhánh 1): Gom nhóm trên PROJECT
    SELECT Dnum, COUNT(*) AS SoDuAn
    FROM dbo.PROJECT
    GROUP BY Dnum
) AS Nhanh2_Proj ON D.Dnumber = Nhanh2_Proj.Dnum
ORDER BY Nhanh1_Emp.LuongTrungBinh DESC
OPTION (USE HINT('ENABLE_PARALLEL_PLAN_PREFERENCE'), MAXDOP 4);
GO

-- ==============================================================================
-- 18.8.3 Song song hóa giữa các truy vấn (Interquery Parallelism)
--        Thực thi đồng thời nhiều truy vấn/giao dịch khác nhau để mở rộng quy mô (Scale up)
--        và tăng thông lượng (Throughput), kết hợp điều khiển đồng thời (Locking/Logging)
--        và đảm bảo tính nhất quán bộ đệm (Cache Coherency).
-- ==============================================================================
SELECT
    scheduler_id            AS [CPU_Scheduler_ID],
    cpu_id                  AS [Logical_CPU_ID],
    status                  AS [TrangThai],
    current_tasks_count     AS [SoTacVuDangChay],
    runnable_tasks_count    AS [SoTacVuSanSang],
    active_workers_count    AS [SoWorkerHoatDong]
FROM sys.dm_os_schedulers
WHERE status = N'VISIBLE ONLINE';
GO


-- ##############################################################################
-- MỤC 18.9: TÓM TẮT VÀ KẾT LUẬN CHƯƠNG 18 (SUMMARY)
-- ##############################################################################

-- [1] Truy vấn tổng kết Chương 18 (Kết hợp toàn bộ quy trình xử lý truy vấn từ 18.1 -> 18.8):
--     + Dịch khối truy vấn & Khử lồng EXISTS bằng Semi-Join (Mục 18.1)
--     + Lọc chọn trên chỉ mục (Mục 18.3)
--     + Nối hai bảng DEPARTMENT và EMPLOYEE (Mục 18.4)
--     + Gom nhóm GROUP BY và tính hàm tổng hợp COUNT, AVG, MAX (Mục 18.6)
--     + Xử lý đường ống Iterator và sắp xếp kết quả ORDER BY (Mục 18.2 & 18.7)
SELECT
    D.Dnumber                                   AS [MaPhong],
    D.Dname                                     AS [TenPhongBan],
    COUNT(E.Ssn)                                AS [SoNhanVien],
    CAST(AVG(E.Salary) AS DECIMAL(10, 2))       AS [LuongTrungBinh],
    MAX(E.Salary)                               AS [LuongCaoNhat]
FROM dbo.DEPARTMENT D
INNER JOIN dbo.EMPLOYEE E ON D.Dnumber = E.Dno
WHERE E.Salary >= 25000
  AND EXISTS (
      SELECT 1
      FROM dbo.PROJECT P
      WHERE P.Dnum = D.Dnumber
  )
GROUP BY D.Dnumber, D.Dname
ORDER BY [LuongTrungBinh] DESC;
GO

-- [2] Bảng tổng hợp toàn bộ các nhóm thuật toán trong Chương 18 (Khớp trang 35 Báo cáo Word):
SELECT *
FROM (VALUES
    (N'18.1',        N'Dịch SQL sang Đại số quan hệ',          N'Query blocks, Semi-join (S=), Anti-join (A=)',                                         N'Làm phẳng truy vấn lồng (Unnesting), chuẩn bị cây truy vấn.'),
    (N'18.2',        N'Sắp xếp ngoài (External Sorting)',      N'External Sort-Merge (Sorting phase + Merging phase)',                                  N'Sắp xếp tệp lớn vượt dung lượng RAM, tối ưu số lượt đọc/ghi block.'),
    (N'18.3',        N'Phép chọn (SELECT)',                    N'Linear/Binary search, Primary/Hash/Clustering/B+-Tree/Bitmap/Functional Index (S1-S10)', N'Tận dụng đường dẫn truy cập (Access path) có độ chọn lọc (sl) thấp nhất.'),
    (N'18.4',        N'Phép kết nối (JOIN)',                   N'Nested-loop, Index nested-loop, Sort-merge, Partition-hash, Hybrid hash-join (J1-J4)', N'Tận dụng bộ đệm (nB - 2 blocks), chọn bảng ngoài nhỏ, giảm I/O đĩa.'),
    (N'18.5 & 18.6', N'PROJECT, Tập hợp, Gom nhóm & Join khác', N'Sort-based / Hash-based duplicate elimination, GROUP BY, Outer/Theta-join',           N'Khử trùng hiệu quả, tính toán hàm tổng hợp trên chỉ mục hoặc phân nhóm.'),
    (N'18.7',        N'Kết hợp phép toán (Pipelining)',        N'Stream-based execution, Giao diện Iterator: Open(), Get_Next(), Close()',              N'Loại bỏ chi phí ghi/đọc các bảng tạm trung gian (Materialization) trên đĩa.'),
    (N'18.8',        N'Xử lý truy vấn song song',              N'Shared-Memory/Disk/Nothing; Phân vùng Round-robin, Range, Hash; Intra/Interquery',    N'Đạt tăng tốc tuyến tính (Linear speed-up) và mở rộng tuyến tính (Linear scale-up).')
) AS BangTongHopChuong18([Mục], [Phép toán / Giai đoạn], [Kỹ thuật & Thuật toán chính], [Mục tiêu tối ưu cốt lõi]);
GO
