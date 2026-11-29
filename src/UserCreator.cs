using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;

namespace FBOCreateUser
{
    /// <summary>Một user lấy từ file Excel.</summary>
    public class UserRow
    {
        public int RowIndex;       // vị trí dòng trên lưới
        public string UserName;
        public string FullName;
        public string Mobile;
        public string Email;
        public bool IsAdmin;
    }

    /// <summary>Một nhóm sử dụng: khai báo ở sheet "Nhóm", thành viên lấy từ cột "Mã nhóm" của sheet user.</summary>
    public class GroupRow
    {
        public int RowIndex;
        public string Code;
        public string Name;
        public List<string> Members = new List<string>();
        public bool Done;          // đã tạo / cập nhật thành công trong lần chạy này
    }

    public class RowResult
    {
        public bool IsGroup;
        public int RowIndex;
        public bool Ok;
        public string Message;
    }

    public class CreateSummary
    {
        public int Created, Existed, Failed;
        public int AdminUsers, AdminUpdated, AdminUpdated2, UnitRightsInserted;
        public int VRightsDeleted, VRightsUpdated, VRightsInserted;
        public int UnitRights2Inserted = -1;   // -1 = không có bảng sysunitrights2
        public string VRightsInfo;
        public string RightsError;
        public int GroupsCreated, GroupsUpdated, GroupsFailed, RightsRecalculated;
        public List<string> RecalcErrors = new List<string>();
    }

    /// <summary>
    /// Thực hiện tạo user (theo Script_Create_Users.sql) và cập nhật quyền ADMIN.
    /// </summary>
    public static class UserCreator
    {
        public const string DefaultPassword = "12341234";
        private const string DefaultPasswordHash = "ed2b1f468c5f915f3f1cf75d7068baae"; // = 12341234
        private const string DefaultLanguage = "v";
        private const int CreatorId = 1;   // id user ADMIN

        public static string Q(string name)
        {
            return "[" + name.Trim().Replace("]", "]]") + "]";
        }

        /// <param name="connStrSys">Chuỗi kết nối có InitialCatalog = Database Sys</param>
        public static CreateSummary Run(string connStrSys, string dbSys, string dbApp,
            List<UserRow> users, List<GroupRow> groups, IProgress<RowResult> progress)
        {
            CreateSummary sum = new CreateSummary();
            sum.AdminUsers = users.Count(u => u.IsAdmin);

            using (SqlConnection cn = new SqlConnection(connStrSys))
            {
                cn.Open();
                CheckPrerequisites(cn, dbSys, dbApp);
                Dictionary<string, int> lim = GetColumnLimits(cn);

                // ---- Bước tạo user: giống vòng lặp cursor trong script
                foreach (UserRow u in users)
                {
                    RowResult r = new RowResult();
                    r.RowIndex = u.RowIndex;
                    try
                    {
                        string tooLong = CheckLength(lim, u);
                        if (tooLong != null) throw new InvalidOperationException(tooLong);
                        if (CreateOne(cn, u))
                        {
                            sum.Created++;
                            r.Message = "Đã tạo (mật khẩu " + DefaultPassword + ")";
                        }
                        else
                        {
                            sum.Existed++;
                            r.Message = "Đã tồn tại - không tạo lại";
                        }
                        r.Ok = true;
                    }
                    catch (Exception ex)
                    {
                        if (!(ex is SqlException) && !(ex is InvalidOperationException)) throw;
                        if (cn.State != ConnectionState.Open) throw;
                        sum.Failed++;
                        r.Ok = false;
                        r.Message = "Lỗi: " + ex.Message;
                    }
                    if (progress != null) progress.Report(r);
                }

                // ---- Nhóm sử dụng (sau khi đã có user)
                if (groups != null && groups.Count > 0)
                    ProcessGroups(cn, dbApp, groups, sum, progress);

                // ---- Bước 4: ADMIN + phân quyền đơn vị cho mọi user
                try
                {
                    SetRights(cn, dbSys, dbApp, users, groups, sum);
                }
                catch (Exception ex)
                {
                    sum.RightsError = ex.Message;
                }
            }
            return sum;
        }

        // Kiểm tra trước khi chạy để không tạo dở dang khi chọn sai database
        private static void CheckPrerequisites(SqlConnection cn, string dbSys, string dbApp)
        {
            if (Scalar(cn, "SELECT DB_ID(@db)", P("@db", SqlDbType.NVarChar, 128, dbApp.Trim())) == null)
                throw new InvalidOperationException("Không tìm thấy Database App '" + dbApp + "' trên server.");

            if (!ObjectExists(cn, "dbo.FastBusiness$System$CreateUser") || !ObjectExists(cn, "dbo.userinfo"))
                throw new InvalidOperationException("Database Sys '" + dbSys + "' không có thủ tục FastBusiness$System$CreateUser " +
                    "hoặc bảng userinfo. Vui lòng kiểm tra lại tên Database Sys.");

            List<string> missing = new List<string>();
            if (!ObjectExists(cn, "dbo.userinfo2")) missing.Add(dbSys + "..userinfo2");
            if (!ObjectExists(cn, Q(dbApp) + ".dbo.sysunitrights")) missing.Add(dbApp + "..sysunitrights");
            if (!ObjectExists(cn, Q(dbApp) + ".dbo.dmdvcs")) missing.Add(dbApp + "..dmdvcs");
            if (missing.Count == 0)
            {
                foreach (string tbl in RightsTables(cn, dbApp))
                    foreach (string col in (tbl == "sysunitrights2"
                        ? new string[] { "user_id", "ma_dvcs", "r_new", "r_edit", "r_del", "r_access", "r_new2", "r_edit2", "r_del2", "r_access2" }
                        : new string[] { "user_id", "ma_dvcs", "r_new", "r_edit", "r_del", "r_access" }))
                        if (Scalar(cn, "SELECT COL_LENGTH(@t, @c)", P("@t", SqlDbType.NVarChar, 400, Q(dbApp) + ".dbo." + tbl),
                                   P("@c", SqlDbType.NVarChar, 128, col)) == null)
                            missing.Add(dbApp + ".." + tbl + "." + col);
                foreach (string col in new string[] { "ma_dvcs", "status" })
                    if (Scalar(cn, "SELECT COL_LENGTH(@t, @c)", P("@t", SqlDbType.NVarChar, 400, Q(dbApp) + ".dbo.dmdvcs"),
                               P("@c", SqlDbType.NVarChar, 128, col)) == null)
                        missing.Add(dbApp + "..dmdvcs." + col);
            }
            if (missing.Count > 0)
                throw new InvalidOperationException("Không tìm thấy bảng/cột: " + string.Join(", ", missing) +
                    ".\r\nVui lòng kiểm tra lại Database Sys / Database App.");
        }

        private static bool CreateOne(SqlConnection cn, UserRow u)
        {
            // IF NOT EXISTS(SELECT 1 FROM userinfo where name=@1)
            object exists = Scalar(cn, "SELECT 1 FROM dbo.userinfo WHERE name = @u",
                P("@u", SqlDbType.VarChar, 32, u.UserName));
            if (exists != null) return false;

            // Giá trị giống script gốc; kiểu dữ liệu theo đúng khai báo của FastBusiness$System$CreateUser.
            // Thủ tục khai báo @Email VARCHAR(32) nên email dài hơn bị cắt -> ghi lại đầy đủ vào userinfo2.e_mail.
            const string sql =
                "EXEC dbo.FastBusiness$System$CreateUser @u, @fn, @mob, @mail, @lang, @p67, @p31, @p33, @p34, @p35, @p36, @p30, @p41, 1\r\n" +
                "EXEC dbo.FastBusiness$System$UpdatePassword '1', @u, @pwd\r\n" +
                "IF LEN(@mail) > 32 UPDATE dbo.userinfo2 SET e_mail = @mail WHERE name = @u";
            using (SqlCommand cmd = new SqlCommand(sql, cn))
            {
                cmd.CommandTimeout = 120;
                cmd.Parameters.Add(P("@u", SqlDbType.VarChar, 32, u.UserName));
                cmd.Parameters.Add(P("@fn", SqlDbType.NVarChar, 1024, u.FullName));
                cmd.Parameters.Add(P("@mob", SqlDbType.VarChar, 32, u.Mobile));
                cmd.Parameters.Add(P("@mail", SqlDbType.VarChar, 128, u.Email));
                cmd.Parameters.Add(P("@lang", SqlDbType.VarChar, 8, DefaultLanguage));
                cmd.Parameters.Add(P("@p67", SqlDbType.TinyInt, 0, (byte)0));
                cmd.Parameters.Add(P("@p31", SqlDbType.VarChar, 4000, ""));
                cmd.Parameters.Add(P("@p33", SqlDbType.TinyInt, 0, (byte)2));
                cmd.Parameters.Add(P("@p34", SqlDbType.Int, 0, 0));
                cmd.Parameters.Add(P("@p35", SqlDbType.Bit, 0, false));
                cmd.Parameters.Add(P("@p36", SqlDbType.Bit, 0, true));
                cmd.Parameters.Add(P("@p30", SqlDbType.Bit, 0, false));
                cmd.Parameters.Add(P("@p41", SqlDbType.Bit, 0, true));
                cmd.Parameters.Add(P("@pwd", SqlDbType.VarChar, 97, DefaultPasswordHash));
                cmd.ExecuteNonQuery();
            }
            return true;
        }

        /// <summary>
        /// Bước 4 (chạy trong 1 transaction) cho toàn bộ user trong file Excel:
        ///  - User có tick ADMIN: userinfo / userinfo2 set admin = 1
        ///  - Mọi user: sysunitrights = user × các đơn vị đang dùng (dmdvcs.status = 1), giá trị 1,1,1,1
        ///  - vsysunitrights (nếu là bảng): đồng bộ theo sysunitrights, kèm name, comment, user_yn
        /// </summary>
        private static void SetRights(SqlConnection cn, string dbSys, string dbApp, List<UserRow> users, List<GroupRow> groups, CreateSummary sum)
        {
            string S = Q(dbSys), A = Q(dbApp);

            // vsysunitrights: tìm ở Database App trước, rồi Database Sys; xác định là bảng (U) hay view (V)
            string vDb = null, vType = null;
            foreach (string db in new string[] { dbApp, dbSys })
            {
                object t = Scalar(cn, "SELECT type FROM " + Q(db) + ".sys.objects WHERE object_id = OBJECT_ID(@n)",
                    P("@n", SqlDbType.NVarChar, 400, Q(db) + ".dbo.vsysunitrights"));
                if (t != null)
                {
                    vDb = db;
                    vType = Convert.ToString(t).Trim();
                    break;
                }
            }
            if (vDb == null) sum.VRightsInfo = "không tìm thấy vsysunitrights - bỏ qua";
            else if (vType == "V") sum.VRightsInfo = vDb + "..vsysunitrights là VIEW - tự lấy theo sysunitrights";
            else sum.VRightsInfo = "bảng " + vDb + "..vsysunitrights";

            // Phải lấy trước khi mở transaction (lệnh ngoài transaction sẽ bị SQL Client từ chối)
            List<string> rightsTables = RightsTables(cn, dbApp);

            using (SqlTransaction tx = cn.BeginTransaction())
            {
                // 1. Dữ liệu từ file Excel -> bảng tạm #USERS
                Exec(cn, tx, "IF OBJECT_ID('tempdb..#USERS') IS NOT NULL DROP TABLE #USERS;\r\n" +
                             "CREATE TABLE #USERS (UserName VARCHAR(32) COLLATE DATABASE_DEFAULT PRIMARY KEY, IsAdmin BIT NOT NULL, IsGroup BIT NOT NULL DEFAULT 0)");
                foreach (IGrouping<string, UserRow> g in users.GroupBy(u => u.UserName.Trim(), StringComparer.OrdinalIgnoreCase))
                    Exec(cn, tx, "INSERT INTO #USERS (UserName, IsAdmin) VALUES (@u, @a)",
                        P("@u", SqlDbType.VarChar, 32, g.Key),
                        P("@a", SqlDbType.Bit, 0, g.Any(x => x.IsAdmin)));
                // Nhóm sử dụng đã tạo / cập nhật thành công cũng được phân quyền đơn vị (sysunitrights2)
                if (groups != null)
                    foreach (GroupRow gr in groups.Where(x => x.Done))
                        Exec(cn, tx, "IF NOT EXISTS (SELECT 1 FROM #USERS WHERE UserName = @u) " +
                                     "INSERT INTO #USERS (UserName, IsAdmin, IsGroup) VALUES (@u, 0, 1)",
                            P("@u", SqlDbType.VarChar, 32, gr.Code));

                // 2. ADMIN: update <Sys>..userinfo / userinfo2 set admin = 1
                sum.AdminUpdated = Exec(cn, tx,
                    "UPDATE u SET admin = 1 FROM " + S + ".dbo.userinfo u JOIN #USERS a ON a.UserName = u.name WHERE a.IsAdmin = 1");
                sum.AdminUpdated2 = Exec(cn, tx,
                    "UPDATE u SET admin = 1 FROM " + S + ".dbo.userinfo2 u JOIN #USERS a ON a.UserName = u.name WHERE a.IsAdmin = 1");

                // 3. Mọi user: quyền trên tất cả đơn vị đang dùng (dmdvcs.status = 1).
                //    Ghi vào sysunitrights và sysunitrights2 (view vsysunitrights đọc từ sysunitrights2).
                foreach (string tbl in rightsTables)
                {
                    // sysunitrights2 có thêm r_new2, r_edit2, r_del2, r_access2 = 0
                    bool v2 = tbl == "sysunitrights2";
                    int n = Exec(cn, tx,
                        "INSERT INTO " + A + ".dbo." + tbl + " (user_id, ma_dvcs, r_new, r_edit, r_del, r_access" +
                        (v2 ? ", r_new2, r_edit2, r_del2, r_access2" : "") + ")\r\n" +
                        "SELECT b.id, d.ma_dvcs, 1, 1, 1, 1" + (v2 ? ", 0, 0, 0, 0" : "") + "\r\n" +
                        "FROM #USERS a\r\n" +
                        // sysunitrights2: user + nhóm (nhóm chỉ có trong userinfo2; id user ở userinfo2 = userinfo)
                        // sysunitrights : chỉ user
                        (v2 ? "JOIN " + S + ".dbo.userinfo2 b ON b.name = a.UserName\r\n"
                            : "JOIN " + S + ".dbo.userinfo b ON b.name = a.UserName\r\n") +
                        "CROSS JOIN " + A + ".dbo.dmdvcs d\r\n" +
                        "WHERE d.status = '1'" + (v2 ? "" : " AND a.IsGroup = 0") + "\r\n" +
                        "  AND NOT EXISTS (SELECT 1 FROM " + A + ".dbo." + tbl + " r\r\n" +
                        "                  WHERE r.user_id = b.id AND r.ma_dvcs = d.ma_dvcs)");
                    if (tbl == "sysunitrights") sum.UnitRightsInserted = n;
                    else sum.UnitRights2Inserted = n;
                }

                // 4. vsysunitrights là bảng: chép đúng theo sysunitrights
                if (vType == "U")
                {
                    string V = Q(vDb) + ".dbo.vsysunitrights";
                    string usersOfExcel =
                        "JOIN " + S + ".dbo.userinfo b ON b.id = v.id\r\n" +
                        "JOIN #USERS a ON a.UserName = b.name\r\n";

                    // Bỏ các dòng sai (ma_dvcs NULL) của các user này
                    sum.VRightsDeleted = Exec(cn, tx,
                        "DELETE v FROM " + V + " v\r\n" + usersOfExcel + "WHERE v.ma_dvcs IS NULL");

                    // Dòng đã có nhưng sai giá trị quyền -> cập nhật theo sysunitrights
                    sum.VRightsUpdated = Exec(cn, tx,
                        "UPDATE v SET r_new = r.r_new, r_edit = r.r_edit, r_del = r.r_del, r_access = r.r_access\r\n" +
                        "FROM " + V + " v\r\n" + usersOfExcel +
                        "JOIN " + A + ".dbo.sysunitrights r ON r.user_id = v.id AND r.ma_dvcs = v.ma_dvcs\r\n" +
                        "WHERE v.r_new <> r.r_new OR v.r_edit <> r.r_edit OR v.r_del <> r.r_del OR v.r_access <> r.r_access\r\n" +
                        "   OR v.r_new IS NULL OR v.r_edit IS NULL OR v.r_del IS NULL OR v.r_access IS NULL");

                    // Dòng còn thiếu -> thêm mới
                    sum.VRightsInserted = Exec(cn, tx,
                        "INSERT INTO " + V + " (id, name, comment, user_yn, ma_dvcs, r_new, r_edit, r_del, r_access)\r\n" +
                        "SELECT b.id, b.name, b.comment, ISNULL(b2.user_yn, 1), r.ma_dvcs, r.r_new, r.r_edit, r.r_del, r.r_access\r\n" +
                        "FROM #USERS a\r\n" +
                        "JOIN " + S + ".dbo.userinfo b ON b.name = a.UserName\r\n" +
                        "LEFT JOIN " + S + ".dbo.userinfo2 b2 ON b2.id = b.id\r\n" +
                        "JOIN " + A + ".dbo.sysunitrights r ON r.user_id = b.id\r\n" +
                        "WHERE NOT EXISTS (SELECT 1 FROM " + V + " v WHERE v.id = b.id AND v.ma_dvcs = r.ma_dvcs)");
                }

                Exec(cn, tx, "DROP TABLE #USERS");
                tx.Commit();
            }
        }

        // Độ dài thực tế của các cột trong userinfo / userinfo2 (lấy giá trị nhỏ nhất giữa 2 bảng).
        // VD: name char(30), comment nchar(30) -> giới hạn 30 ký tự.
        private static Dictionary<string, int> GetColumnLimits(SqlConnection cn)
        {
            Dictionary<string, int> lim = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            const string sql =
                "SELECT COLUMN_NAME, MIN(CHARACTER_MAXIMUM_LENGTH) FROM INFORMATION_SCHEMA.COLUMNS " +
                "WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME IN ('userinfo', 'userinfo2') " +
                "  AND COLUMN_NAME IN ('name', 'comment', 'comment2', 'dien_thoai', 'e_mail') " +
                "  AND CHARACTER_MAXIMUM_LENGTH > 0 " +
                "GROUP BY COLUMN_NAME";
            using (SqlCommand cmd = new SqlCommand(sql, cn))
            using (SqlDataReader rd = cmd.ExecuteReader())
                while (rd.Read()) lim[rd.GetString(0)] = rd.GetInt32(1);
            return lim;
        }

        // Kiểm tra trước khi gọi thủ tục: dữ liệu dài hơn cột sẽ gây lỗi
        // "String or binary data would be truncated" giữa chừng và để lại user tạo dở.
        private static string CheckLength(Dictionary<string, int> lim, UserRow u)
        {
            string e;
            if ((e = Over(lim, "name", u.UserName, "Tên đăng nhập")) != null) return e;
            if ((e = Over(lim, "comment", u.FullName, "Họ tên")) != null) return e;
            if ((e = Over(lim, "comment2", u.FullName, "Họ tên")) != null) return e;
            if ((e = Over(lim, "dien_thoai", u.Mobile, "SĐT")) != null) return e;
            if ((e = Over(lim, "e_mail", u.Email, "Email")) != null) return e;
            return null;
        }

        private static string Over(Dictionary<string, int> lim, string col, string value, string label)
        {
            int max;
            if (value == null || !lim.TryGetValue(col, out max) || value.Length <= max) return null;
            return label + " dài " + value.Length + " ký tự, cột " + col + " chỉ chứa được " + max + " ký tự";
        }

        // ===================================================== NHÓM SỬ DỤNG
        // Làm lại đúng các lệnh FBO chạy khi "Khai báo nhóm sử dụng" (theo các file trace):
        //  - Nhóm mới  : insert userinfo2 (user_yn = 0, user_lst = danh sách user), userinfo9, xóa trắng quyền.
        //  - Nhóm đã có: nối thêm user vào user_lst, gọi UpdateUserRights / SetAccessRight / UpdateVoucherLockedDate4Group.
        //  - Sau đó với mỗi user mới vào nhóm: fs_UpdateSysActionRights + tính lại quyền trong userinfo
        //    = quyền riêng (userinfo2 của user) nối với quyền của các nhóm chứa user đó.
        private static void ProcessGroups(SqlConnection cn, string dbApp, List<GroupRow> groups,
            CreateSummary sum, IProgress<RowResult> progress)
        {
            bool hasAccessRights = ObjectExists(cn, "dbo.accessrights");
            bool hasEditAll = Scalar(cn, "SELECT COL_LENGTH('dbo.userinfo2', 'r_edit_all')") != null;
            List<string> recalc = new List<string>();

            foreach (GroupRow g in groups)
            {
                RowResult r = new RowResult();
                r.RowIndex = g.RowIndex;
                r.IsGroup = true;
                try
                {
                    // Chỉ đưa vào nhóm những user đang có trong hệ thống
                    List<string> members = new List<string>(), missing = new List<string>();
                    foreach (string m in g.Members)
                    {
                        if (Scalar(cn, "SELECT 1 FROM dbo.userinfo2 WHERE name = @u AND ISNULL(user_yn, 1) <> 0",
                                P("@u", SqlDbType.VarChar, 30, m)) != null) members.Add(m);
                        else missing.Add(m);
                    }

                    object[] info = Row(cn, "SELECT id, ISNULL(user_yn, 1), ISNULL(CAST(user_lst AS VARCHAR(MAX)), ''), RTRIM(comment) " +
                                            "FROM dbo.userinfo2 WHERE name = @g", P("@g", SqlDbType.VarChar, 30, g.Code));
                    if (info == null)
                    {
                        CreateGroup(cn, g, string.Join(", ", members));
                        foreach (string m in members) AddOnce(recalc, m);
                        sum.GroupsCreated++;
                        r.Message = "Đã tạo nhóm (" + members.Count + " thành viên)";
                    }
                    else
                    {
                        if (Convert.ToInt32(info[1]) != 0)
                            throw new InvalidOperationException("Mã nhóm trùng với tên đăng nhập của một người sử dụng");

                        int gid = Convert.ToInt32(info[0]);
                        string oldLst = Convert.ToString(info[2]).Trim();
                        string oldName = Convert.ToString(info[3]);
                        List<string> oldItems = SplitList(oldLst);
                        List<string> added = members.Where(m => !oldItems.Contains(m, StringComparer.OrdinalIgnoreCase)).ToList();
                        bool rename = g.Name.Length > 0 && g.Name != oldName;

                        if (added.Count == 0 && !rename)
                        {
                            r.Message = "Nhóm đã có, không thay đổi";
                        }
                        else
                        {
                            string newLst = oldLst;
                            if (added.Count > 0)
                                newLst = (oldLst.Length > 0 ? oldLst + ", " : "") + string.Join(", ", added);
                            UpdateGroup(cn, dbApp, g, gid, oldLst, newLst, added, rename, hasAccessRights);
                            foreach (string m in added) AddOnce(recalc, m);
                            sum.GroupsUpdated++;
                            r.Message = "Nhóm đã có" + (added.Count > 0 ? " - thêm " + added.Count + " thành viên" : "") +
                                        (rename ? " - đổi tên nhóm" : "");
                        }
                    }
                    if (missing.Count > 0) r.Message += " | Bỏ qua user chưa có: " + string.Join(", ", missing);
                    g.Done = true;
                    r.Ok = true;
                }
                catch (Exception ex)
                {
                    if (!(ex is SqlException) && !(ex is InvalidOperationException)) throw;
                    if (cn.State != ConnectionState.Open) throw;
                    sum.GroupsFailed++;
                    r.Ok = false;
                    r.Message = "Lỗi: " + ex.Message;
                }
                if (progress != null) progress.Report(r);
            }

            // Tính lại quyền cho các user vừa được đưa vào nhóm
            foreach (string u in recalc)
            {
                try
                {
                    RecalcUserRights(cn, u, hasEditAll);
                    sum.RightsRecalculated++;
                }
                catch (SqlException ex)
                {
                    sum.RecalcErrors.Add(u + ": " + ex.Message);
                }
            }
        }

        // Theo trace "Khai báo nhóm sử dụng" (thêm mới)
        private static void CreateGroup(SqlConnection cn, GroupRow g, string userLst)
        {
            const string sql =
                "INSERT INTO dbo.userinfo2(name, comment, comment2, password, admin, group_id, user_yn, user_lst, dien_thoai, e_mail, d_language, alz_yn, " +
                "  r_access_deny, menu_hide, restrict_yn, restrict_users, pwd_type, pwd_daychange, pwd_nextlogin_yn, pwd_useold_yn, pwd_pass1, pwd_pass2, " +
                "  keys, rkey, status, datetime0, datetime2, user_id0, user_id2)\r\n" +
                "VALUES(@g, @n, @n, '', 0, 0, 0, @lst, '', '', '', 0, '', '', 0, '', '', '', '', '', '', '', '', '', '1', GETDATE(), GETDATE(), @c, @c)\r\n" +
                "DECLARE @id INT\r\n" +
                "SELECT @id = id FROM dbo.userinfo2 WHERE name = @g\r\n" +
                "INSERT INTO dbo.userinfo9 VALUES(@id, '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '')\r\n" +
                "UPDATE dbo.userinfo2 SET r_access = '', r_new = '', r_edit = '', r_del = '', r_read = '', r_edit_all = '', r_del_all = '', " +
                "  r_print = '', r_post = '', r_access2 = '', r_new2 = '', r_edit2 = '', r_del2 = '', r_read2 = '', r_edit_all2 = '', " +
                "  r_del_all2 = '', r_print2 = '', r_post2 = '' WHERE id = @id";
            using (SqlCommand cmd = new SqlCommand(sql, cn))
            {
                cmd.CommandTimeout = 120;
                cmd.Parameters.Add(P("@g", SqlDbType.VarChar, 30, g.Code));
                cmd.Parameters.Add(P("@n", SqlDbType.NVarChar, 30, g.Name));
                cmd.Parameters.Add(P("@lst", SqlDbType.VarChar, 3000, userLst));
                cmd.Parameters.Add(P("@c", SqlDbType.Int, 0, CreatorId));
                cmd.ExecuteNonQuery();
            }
        }

        // Theo trace "Thêm user vào nhóm" (sửa nhóm đã có)
        private static void UpdateGroup(SqlConnection cn, string dbApp, GroupRow g, int gid, string oldLst, string newLst,
            List<string> added, bool rename, bool hasAccessRights)
        {
            if (rename)
                Exec(cn, null, "UPDATE dbo.userinfo2 SET comment = @n WHERE name = @g",
                    P("@n", SqlDbType.NVarChar, 30, g.Name), P("@g", SqlDbType.VarChar, 30, g.Code));
            if (added.Count > 0)
                Exec(cn, null, "UPDATE dbo.userinfo2 SET user_lst = @lst WHERE name = @g",
                    P("@lst", SqlDbType.VarChar, 3000, newLst), P("@g", SqlDbType.VarChar, 30, g.Code));
            Exec(cn, null, "UPDATE dbo.userinfo2 SET comment2 = comment WHERE name = @g", P("@g", SqlDbType.VarChar, 30, g.Code));

            if (added.Count == 0) return;
            foreach (string u in added)
            {
                Exec(cn, null, "EXEC dbo.FastBusiness$System$UpdateUserRights @u, @app",
                    P("@u", SqlDbType.VarChar, 30, u), P("@app", SqlDbType.NVarChar, 128, dbApp));
                if (hasAccessRights)
                {
                    object uid = Scalar(cn, "SELECT id FROM dbo.userinfo2 WHERE RTRIM(name) = @u", P("@u", SqlDbType.VarChar, 30, u));
                    if (uid != null)
                        Exec(cn, null, "EXEC dbo.FastBusiness$System$SetAccessRight @id, @app, '4'",
                            P("@id", SqlDbType.Int, 0, Convert.ToInt32(uid)), P("@app", SqlDbType.NVarChar, 128, dbApp));
                }
            }
            if (oldLst.Length > 0)
                Exec(cn, null, "EXEC dbo.FastBusiness$System$UpdateVoucherLockedDate4Group @gid, @lst, @app",
                    P("@gid", SqlDbType.Int, 0, gid), P("@lst", SqlDbType.VarChar, 3000, oldLst), P("@app", SqlDbType.NVarChar, 128, dbApp));
            Exec(cn, null, "EXEC dbo.FastBusiness$System$UpdateVoucherLockedDate4Group @gid, @lst, @app",
                P("@gid", SqlDbType.Int, 0, gid), P("@lst", SqlDbType.VarChar, 3000, newLst), P("@app", SqlDbType.NVarChar, 128, dbApp));
        }

        // Phần FBO tự làm sau khi lưu nhóm (Treeview.Update.MenuRight):
        // userinfo.r_xxx = userinfo2.r_xxx của user + r_xxx của từng nhóm có chứa user trong user_lst (nối chuỗi).
        private static void RecalcUserRights(SqlConnection cn, string user, bool hasEditAll)
        {
            Exec(cn, null, "EXEC dbo.fs_UpdateSysActionRights @u", P("@u", SqlDbType.VarChar, 30, user));

            string[] cols = hasEditAll
                ? new string[] { "r_access", "r_new", "r_edit", "r_del", "r_read", "r_edit_all", "r_del_all", "r_print" }
                : new string[] { "r_access", "r_new", "r_edit", "r_del", "r_print" };
            string sel = string.Join(", ", cols.Select(c => "ISNULL(CAST(" + c + " AS VARCHAR(MAX)), '')"));
            string sql =
                "SELECT 0 AS k, id, " + sel + " FROM dbo.userinfo2 WHERE name = @u\r\n" +
                "UNION ALL SELECT 1, id, " + sel + " FROM dbo.userinfo2\r\n" +
                "WHERE CHARINDEX(',' + RTRIM(@u) + ',', ',' + REPLACE(CAST(user_lst AS VARCHAR(MAX)), ' ', '') + ',') > 0\r\n" +
                "ORDER BY k, id";

            System.Text.StringBuilder[] acc = cols.Select(c => new System.Text.StringBuilder()).ToArray();
            using (SqlCommand cmd = new SqlCommand(sql, cn))
            {
                cmd.Parameters.Add(P("@u", SqlDbType.VarChar, 30, user));
                using (SqlDataReader rd = cmd.ExecuteReader())
                    while (rd.Read())
                        for (int i = 0; i < cols.Length; i++) acc[i].Append(rd.GetString(i + 2));
            }

            using (SqlCommand cmd = new SqlCommand(
                "UPDATE dbo.userinfo SET " + string.Join(", ", cols.Select(c => c + " = @" + c)) + " WHERE name = @u", cn))
            {
                cmd.CommandTimeout = 120;
                for (int i = 0; i < cols.Length; i++)
                    cmd.Parameters.Add(P("@" + cols[i], SqlDbType.VarChar, -1, acc[i].ToString()));
                cmd.Parameters.Add(P("@u", SqlDbType.VarChar, 30, user));
                cmd.ExecuteNonQuery();
            }
        }

        public static List<string> SplitList(string s)
        {
            return (s ?? "").Split(',').Select(x => x.Trim()).Where(x => x.Length > 0).ToList();
        }

        private static void AddOnce(List<string> list, string v)
        {
            if (!list.Contains(v, StringComparer.OrdinalIgnoreCase)) list.Add(v);
        }

        private static object[] Row(SqlConnection cn, string sql, params SqlParameter[] ps)
        {
            using (SqlCommand cmd = new SqlCommand(sql, cn))
            {
                cmd.Parameters.AddRange(ps);
                using (SqlDataReader rd = cmd.ExecuteReader())
                {
                    if (!rd.Read()) return null;
                    object[] v = new object[rd.FieldCount];
                    rd.GetValues(v);
                    return v;
                }
            }
        }

        // Các bảng phân quyền đơn vị cần ghi: sysunitrights (luôn có) + sysunitrights2 nếu là bảng
        private static List<string> RightsTables(SqlConnection cn, string dbApp)
        {
            List<string> list = new List<string>();
            list.Add("sysunitrights");
            object t = Scalar(cn, "SELECT type FROM " + Q(dbApp) + ".sys.objects WHERE object_id = OBJECT_ID(@n)",
                P("@n", SqlDbType.NVarChar, 400, Q(dbApp) + ".dbo.sysunitrights2"));
            if (t != null && Convert.ToString(t).Trim() == "U") list.Add("sysunitrights2");
            return list;
        }

        // ------------------------------------------------ tiện ích
        private static bool ObjectExists(SqlConnection cn, string name)
        {
            return Scalar(cn, "SELECT OBJECT_ID(@n)", P("@n", SqlDbType.NVarChar, 400, name)) != null;
        }

        private static object Scalar(SqlConnection cn, string sql, params SqlParameter[] ps)
        {
            using (SqlCommand cmd = new SqlCommand(sql, cn))
            {
                cmd.Parameters.AddRange(ps);
                object v = cmd.ExecuteScalar();
                return v == DBNull.Value ? null : v;
            }
        }

        private static int Exec(SqlConnection cn, SqlTransaction tx, string sql, params SqlParameter[] ps)
        {
            using (SqlCommand cmd = new SqlCommand(sql, cn, tx))
            {
                cmd.CommandTimeout = 300;
                cmd.Parameters.AddRange(ps);
                return cmd.ExecuteNonQuery();
            }
        }

        private static SqlParameter P(string name, SqlDbType type, int size, object value)
        {
            SqlParameter p = new SqlParameter(name, type);
            if (size != 0) p.Size = size;   // -1 = MAX
            p.Value = value ?? (object)DBNull.Value;
            return p;
        }
    }
}
