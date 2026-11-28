/* ==============================================================================
   FILE 1: TaoDB_NhapData_Chuong18.sql
   ĐỀ TÀI: CHƯƠNG 18 - CÁC CHIẾN LƯỢC XỬ LÝ TRUY VẤN (QUERY PROCESSING STRATEGIES)
   MỤC ĐÍCH:
     1. Khởi tạo Cơ sở dữ liệu (CREATE DATABASE CHUONG18_DBMS).
     2. Tạo toàn bộ cấu trúc Bảng, Khóa chính, Khóa ngoại, Schema và Phân vùng (CREATE TABLE).
     3. Nhập đầy đủ dữ liệu mẫu (INSERT INTO) phục vụ tất cả các mục từ 18.1 đến 18.9.
   HƯỚNG DẪN SỬ DỤNG:
     - Bôi đen toàn bộ hoặc nhấn F5 (Execute) để chạy file này trước tiên.
     - Sau khi chạy xong, mở file MinhHoa_Chuong18.sql để thuyết trình từ 18.1 -> 18.9.
   ============================================================================== */

USE master;
GO

-- Tạo mới hoặc làm sạch Database CHUONG18_DBMS để luôn sẵn sàng chạy lại từ đầu
IF DB_ID(N'CHUONG18_DBMS') IS NOT NULL
BEGIN
    ALTER DATABASE CHUONG18_DBMS SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE CHUONG18_DBMS;
END
GO

CREATE DATABASE CHUONG18_DBMS;
GO

USE CHUONG18_DBMS;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
SET NOCOUNT ON;
GO


-- ##############################################################################
-- PHẦN 1: TẠO CẤU TRÚC BẢNG CHUẨN 3NF LƯỢC ĐỒ COMPANY (PHỤC VỤ MỤC 18.1 -> 18.9)
-- ##############################################################################

-- 1.1. Bảng DEPARTMENT (Phòng ban)
--      + Dnumber dùng NONCLUSTERED PK để nhường Clustered Index trên EMPLOYEE(Dno) minh họa S5
--      + Zipcode phục vụ ví dụ phản kết nối Anti-Join Q(AJ) ở Mục 18.1.1
CREATE TABLE dbo.DEPARTMENT (
    Dnumber INT PRIMARY KEY NONCLUSTERED,
    Dname NVARCHAR(50) NOT NULL UNIQUE,
    Zipcode INT
);

-- 1.2. Bảng EMPLOYEE (Nhân viên)
--      + Ssn dùng NONCLUSTERED PK để minh họa S2, S3a, S4 (Mục 18.3)
--      + Age, Salary, Commission_pct, Dno phục vụ đầy đủ các mục 18.1 -> 18.9
CREATE TABLE dbo.EMPLOYEE (
    Ssn VARCHAR(9) PRIMARY KEY NONCLUSTERED,
    Fname NVARCHAR(50) NOT NULL,
    Lname NVARCHAR(50) NOT NULL,
    Sex CHAR(1) CHECK (Sex IN ('M', 'F')),
    Age INT,
    Salary DECIMAL(10, 2),
    Commission_pct DECIMAL(4, 2),
    Dno INT NOT NULL,
    CONSTRAINT FK_Employee_Department FOREIGN KEY (Dno) REFERENCES dbo.DEPARTMENT(Dnumber)
);

-- 1.3. Bảng PROJECT (Dự án)
CREATE TABLE dbo.PROJECT (
    Pnumber INT PRIMARY KEY,
    Pname NVARCHAR(50) NOT NULL,
    Dnum INT NOT NULL,
    CONSTRAINT FK_Project_Department FOREIGN KEY (Dnum) REFERENCES dbo.DEPARTMENT(Dnumber)
);

-- 1.4. Bảng WORKS_ON (Phân công công việc - Quan hệ n-n giữa EMPLOYEE và PROJECT)
--      + Khóa chính phức hợp (Essn, Pno) phục vụ minh họa S9 (Composite Index - Mục 18.3.2)
CREATE TABLE dbo.WORKS_ON (
    Essn VARCHAR(9),
    Pno INT,
    Hours DECIMAL(4, 1),
    PRIMARY KEY (Essn, Pno),
    CONSTRAINT FK_WorksOn_Employee FOREIGN KEY (Essn) REFERENCES dbo.EMPLOYEE(Ssn),
    CONSTRAINT FK_WorksOn_Project FOREIGN KEY (Pno) REFERENCES dbo.PROJECT(Pnumber)
);
GO


-- ##############################################################################
-- PHẦN 2: TẠO SCHEMA & BẢNG DỮ LIỆU LỚN JOINDEMO (PHỤC VỤ MỤC 18.4 - JOIN)
--   + JOINDEMO.DEPARTMENT : 50 phòng ban (có thêm cột Mgr_ssn để minh họa OP7)
--   + JOINDEMO.EMPLOYEE   : 100.000 nhân viên (mỗi dòng có Address 200 ký tự)
--   + Cả hai là bảng HEAP (chưa có Index) để đo lường sự chênh lệch chi phí I/O thật
-- ##############################################################################

CREATE SCHEMA JOINDEMO;
GO

CREATE TABLE JOINDEMO.DEPARTMENT (
    Dnumber INT NOT NULL,
    Dname NVARCHAR(50) NOT NULL,
    Mgr_ssn VARCHAR(9) NOT NULL
);

CREATE TABLE JOINDEMO.EMPLOYEE (
    Ssn VARCHAR(9) NOT NULL,
    Fname NVARCHAR(50) NOT NULL,
    Lname NVARCHAR(50) NOT NULL,
    Salary DECIMAL(10, 2) NOT NULL,
    Dno INT NOT NULL,
    Address CHAR(200) NOT NULL
);
GO


-- ##############################################################################
-- PHẦN 3: TẠO HÀM PHÂN VÙNG & BẢNG PHÂN VÙNG (PHỤC VỤ MỤC 18.8 - XỬ LÝ SONG SONG)
--   + Chia cột Lương (Salary) thành 3 khoảng (Range Partitioning):
--     Partition 1: <= 25.000 | Partition 2: 25.001 - 38.000 | Partition 3: > 38.000
-- ##############################################################################

CREATE PARTITION FUNCTION pf_SalaryRange (DECIMAL(10, 2))
AS RANGE RIGHT FOR VALUES (25000, 38000);
GO

CREATE PARTITION SCHEME ps_SalaryRange
AS PARTITION pf_SalaryRange ALL TO ([PRIMARY]);
GO

CREATE TABLE dbo.DEPARTMENT_PARALLEL (
    Dnumber INT PRIMARY KEY NONCLUSTERED,
    Dname NVARCHAR(50) NOT NULL UNIQUE,
    Zipcode INT
);

CREATE TABLE dbo.EMPLOYEE_PARALLEL (
    Ssn VARCHAR(9) NOT NULL,
    Fname NVARCHAR(50) NOT NULL,
    Lname NVARCHAR(50) NOT NULL,
    Sex CHAR(1),
    Age INT,
    Salary DECIMAL(10, 2) NOT NULL,
    Dno INT NOT NULL,
    CONSTRAINT PK_Employee_Parallel PRIMARY KEY (Ssn, Salary)
) ON ps_SalaryRange(Salary);
GO


-- ##############################################################################
-- PHẦN 4: NHẬP DỮ LIỆU MẪU CHUẨN LƯỢC ĐỒ COMPANY (PHỤC VỤ MỤC 18.1 -> 18.7 & 18.9)
-- ##############################################################################
PRINT N'1. Đang nhập dữ liệu mẫu lược đồ COMPANY (DEPARTMENT, EMPLOYEE, PROJECT, WORKS_ON)...';

-- 4.1. Bảng DEPARTMENT (Phòng 5 có Zipcode = 30332 khớp ví dụ Q(AJ) Mục 18.1.1)
INSERT INTO dbo.DEPARTMENT (Dnumber, Dname, Zipcode) VALUES
(1, N'Headquarters',   77001),
(4, N'Administration', 77494),
(5, N'Research',       30332);

-- 4.2. Bảng EMPLOYEE
--      + Lương cao nhất phòng 5 là Franklin Wong (40.000) -> Khối trong Mục 18.1 ra c = 40.000
--      + Nhân viên lương > 40.000 là Jennifer Wallace (43.000) và James Borg (250.000) -> Khớp Mục 18.1
--      + James Borg lương 250.000 (> 200.000) ở phòng 1 -> Q(SJ) Mục 18.1.1 ra đúng 1 phòng ban
--      + Phòng 5 (Zipcode 30332) có 4 nhân viên -> Q(AJ) Mục 18.1.1 loại 4 người, còn đúng 3 nhân viên
INSERT INTO dbo.EMPLOYEE (Ssn, Fname, Lname, Sex, Age, Salary, Commission_pct, Dno) VALUES
('123456789', N'John',     N'Smith',   'M', 32,  30000.00, 0.10, 5),
('333445555', N'Franklin', N'Wong',    'M', 45,  40000.00, 0.15, 5),
('999887777', N'Alicia',   N'Zelaya',  'F', 25,  25000.00, 0.05, 4),
('987654321', N'Jennifer', N'Wallace', 'F', 48,  43000.00, NULL, 4),
('666884444', N'Ramesh',   N'Narayan', 'M', 36,  38000.00, NULL, 5),
('453453453', N'Joyce',    N'English', 'F', 24,  25000.00, 0.10, 5),
('888665555', N'James',    N'Borg',    'M', 55, 250000.00, NULL, 1);

-- 4.3. Bảng PROJECT
INSERT INTO dbo.PROJECT (Pnumber, Pname, Dnum) VALUES
(1,  N'ProductX',        5),
(2,  N'ProductY',        5),
(10, N'Computerization', 4),
(20, N'Reorganization',  1);

-- 4.4. Bảng WORKS_ON
INSERT INTO dbo.WORKS_ON (Essn, Pno, Hours) VALUES
('123456789',  1, 32.5),
('123456789',  2,  7.5),
('333445555',  2, 10.0),
('333445555', 10, 10.0),
('999887777', 10, 30.0),
('987654321', 20, 15.0);
GO


-- ##############################################################################
-- PHẦN 5: NHẬP DỮ LIỆU LỚN CHO SCHEMA JOINDEMO (PHỤC VỤ MỤC 18.4 - JOIN)
--   + 50 phòng ban và 100.000 nhân viên
-- ##############################################################################
PRINT N'2. Đang nhập dữ liệu lớn cho JOINDEMO (50 phòng ban, 100.000 nhân viên)...';

;WITH N AS (
    SELECT TOP (100000) ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) AS n
    FROM sys.all_objects AS a
    CROSS JOIN sys.all_objects AS b
)
INSERT INTO JOINDEMO.EMPLOYEE (Ssn, Fname, Lname, Salary, Dno, Address)
SELECT
    RIGHT('000000000' + CAST(n AS VARCHAR(9)), 9),
    N'Emp' + CAST(n AS NVARCHAR(10)),
    N'Lname' + CAST(n AS NVARCHAR(10)),
    30000 + (n % 50) * 1000,
    (n % 50) + 1,
    REPLICATE('x', 200)
FROM N;

-- Trưởng phòng của phòng d là nhân viên có Ssn = d
INSERT INTO JOINDEMO.DEPARTMENT (Dnumber, Dname, Mgr_ssn)
SELECT
    d,
    N'Dept' + CAST(d AS NVARCHAR(5)),
    RIGHT('000000000' + CAST(d AS VARCHAR(9)), 9)
FROM (
    SELECT TOP (50) ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) AS d
    FROM sys.all_objects
) AS x;
GO


-- ##############################################################################
-- PHẦN 6: NHẬP DỮ LIỆU PHÂN VÙNG CHO MỤC 18.8 (XỬ LÝ TRUY VẤN SONG SONG)
--   + 5 phòng ban và 14 nhân viên trải đều trên 3 phân vùng Lương/Tuổi
-- ##############################################################################
PRINT N'3. Đang nhập dữ liệu phân vùng cho Mục 18.8 (DEPARTMENT_PARALLEL, EMPLOYEE_PARALLEL)...';

INSERT INTO dbo.DEPARTMENT_PARALLEL (Dnumber, Dname, Zipcode) VALUES
(1, N'Headquarters',   77001),
(2, N'IT & Systems',   30332),
(3, N'Marketing',      77494),
(4, N'Administration', 30332),
(5, N'Research',       77001);

INSERT INTO dbo.EMPLOYEE_PARALLEL (Ssn, Fname, Lname, Sex, Age, Salary, Dno) VALUES
-- 7 nhân viên gốc từ giáo trình:
('123456789', N'John',     N'Smith',   'M', 32,  30000.00, 5),
('333445555', N'Franklin', N'Wong',    'M', 45,  40000.00, 5),
('999887777', N'Alicia',   N'Zelaya',  'F', 25,  25000.00, 4),
('987654321', N'Jennifer', N'Wallace', 'F', 48,  43000.00, 4),
('666884444', N'Ramesh',   N'Narayan', 'M', 36,  38000.00, 5),
('453453453', N'Joyce',    N'English', 'F', 24,  25000.00, 5),
('888665555', N'James',    N'Borg',    'M', 55,  55000.00, 1),
-- 7 nhân viên bổ sung để đa dạng hóa 3 phân vùng (Partitions):
('987987987', N'Ahmad',    N'Jabbar',  'M', 29,  25000.00, 4),
('111223333', N'David',    N'Miller',  'M', 27,  32000.00, 2),
('222334444', N'Sarah',    N'Connor',  'F', 34,  41000.00, 2),
('444556666', N'Michael',  N'Scott',   'M', 42,  46000.00, 3),
('555667777', N'Pam',      N'Beesly',  'F', 23,  24000.00, 3),
('777889999', N'Dwight',   N'Schrute', 'M', 38,  36000.00, 3),
('999001111', N'Angela',   N'Martin',  'F', 31,  35000.00, 1);
GO

SET NOCOUNT OFF;
GO


-- ##############################################################################
-- PHẦN 7: KIỂM TRA NHANH KẾT QUẢ KHỞI TẠO & NẠP DỮ LIỆU
-- ##############################################################################
SELECT N'dbo.DEPARTMENT'          AS [Tên Bảng], COUNT(*) AS [Số Dòng Đã Nạp] FROM dbo.DEPARTMENT
UNION ALL
SELECT N'dbo.EMPLOYEE',                          COUNT(*) FROM dbo.EMPLOYEE
UNION ALL
SELECT N'dbo.PROJECT',                           COUNT(*) FROM dbo.PROJECT
UNION ALL
SELECT N'dbo.WORKS_ON',                          COUNT(*) FROM dbo.WORKS_ON
UNION ALL
SELECT N'JOINDEMO.DEPARTMENT',                   COUNT(*) FROM JOINDEMO.DEPARTMENT
UNION ALL
SELECT N'JOINDEMO.EMPLOYEE',                     COUNT(*) FROM JOINDEMO.EMPLOYEE
UNION ALL
SELECT N'dbo.DEPARTMENT_PARALLEL',               COUNT(*) FROM dbo.DEPARTMENT_PARALLEL
UNION ALL
SELECT N'dbo.EMPLOYEE_PARALLEL',                 COUNT(*) FROM dbo.EMPLOYEE_PARALLEL;
GO

PRINT N'=== ĐÃ TẠO DATABASE, BẢNG VÀ NHẬP DỮ LIỆU THÀNH CÔNG! MỜI MỞ FILE MinhHoa_Chuong18.sql ĐỂ THUYẾT TRÌNH ===';
GO
