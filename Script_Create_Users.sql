-- Tạo bảng tạm và đưa thông tin các user cần tạo vào bảng 
CREATE TABLE #USERINFO (
		UserName VARCHAR(32), -- Cột Tên đăng nhập trong file Excel
		FullName NVARCHAR(1024), -- Cột Họ tên trong file Excel
		Mobile VARCHAR(32), -- Cột SĐT trong file Excel
		Email VARCHAR(32), -- Cột Email trong file Excel
		Language VARCHAR(8)) -- Ngầm định giá trị = 'v' tiếng Việt

-- Insert bổ sung ds user vào bảng
insert into #USERINFO SELECT '<UserName>' , N'<FullName>','<Mobile>','Email','<Ngầm định giá trị = ''v''>'

--Tool sẽ kiểm tra chương trình đã có user chưa, nếu chưa có thì tạo 
declare @0 int,@1 char(32),@2 nchar(1024),@3 nchar(30),@4 char(32),@5 char(48),@6 varchar(8),@7 varchar(256),@8 tinyint,@9 nvarchar(4000),@10 nvarchar(4000),@11 nvarchar(4000),@12 nvarchar(4000),@13 nvarchar(4000),@14 nvarchar(4000),@15 nvarchar(4000),@16 nvarchar(4000),@17 nvarchar(4000),@18 nvarchar(4000),@19 nvarchar(4000),@20 nvarchar(4000),@21 nvarchar(4000),@22 nvarchar(4000),@23 nvarchar(4000),@24 numeric(3,0),@25 datetime,@26 datetime,@27 nvarchar(4000),@28 tinyint,@29 varchar(3000),@30 tinyint,@31 varchar(3000),@32 datetime,@33 tinyint,@34 int,@35 tinyint,@36 tinyint,@37 varchar(256),@38 varchar(256),@39 varchar(6),@40 varchar(16),@41 char(1),@42 datetime,@43 datetime,@44 int,@45 int,@46 char(16),@47 char(16),@48 char(16),@49 numeric(16,4),@50 numeric(16,4),@51 numeric(16,4),@52 smalldatetime,@53 smalldatetime,@54 smalldatetime,@55 nchar(64),@56 nchar(64),@57 nchar(64),@58 char(16),@59 char(16),@60 char(16),@61 numeric(16,4),@62 numeric(16,4),@63 numeric(16,4),@64 smalldatetime,@65 smalldatetime,@66 smalldatetime,@67 tinyint,@68 nvarchar(4000),@69 nvarchar(4000),@70 nvarchar(4000),@71 nvarchar(4000),@72 bit,@73 bit,@74 nvarchar(32)
select @0=0, @3='',@7='',@8=0,@9='',@10='',@11='',@12='',@13='',@14='',@15='',@16='',@17='',@18='',@19='',@20='',@21='',@22='',@23='',@24=0,@25=null,@26=null,@27='',@28=1,@29='',@30=0,@31= '',@32=null,@33=2,@34=0,@35=0,@36=1,@37='',@38='',@39='',@40= '',@41= '1',@42=null,@43=null,@44=0,@45=0,@46='',@47='',@48='',@49=0,@50=0,@51=0,@52=null,@53=null,@54=null,@55='',@56='',@57='',@58='',@59='',@60='',@61=0,@62=0,@63=0,@64=null,@65=null,@66=null,@67= '0',@68='',@69='',@70='',@71='',@72=0,@73=0,@74= ''
declare @$pass varchar(97),@$chkpass int,@$chkdup int,@$pwd_update_yn int,@$rkey varchar(1)

DECLARE cur CURSOR FOR SELECT UserName , FullName , Mobile , Email , [Language] FROM #USERINFO 
OPEN cur
FETCH NEXT FROM cur INTO @1 ,@2 ,@4 ,@5 ,@6 
WHILE @@FETCH_STATUS = 0
BEGIN 

	IF NOT EXISTS(SELECT 1 FROM userinfo where name=@1) BEGIN
		exec dbo.FastBusiness$System$CreateUser @1, @2, @4, @5, @6, @67, @31, @33, @34, @35, @36, @30, @41, 1
		-- Tạo pass mặc định tạo 12341234
		exec dbo.FastBusiness$System$UpdatePassword '1', @1, 'ed2b1f468c5f915f3f1cf75d7068baae'
	END

FETCH NEXT FROM cur INTO @1 ,@2 ,@4 ,@5 ,@6
END
CLOSE cur
DEALLOCATE cur


	