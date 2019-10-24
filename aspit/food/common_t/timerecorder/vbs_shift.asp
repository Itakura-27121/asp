<!-- vbs_shift.asp -->
<%
'************************************************************************
'*	ファイル名　: vbs_shift.asp
'*  機能概要　　: シフトデータ取得関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*  　　        : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'************************************************************************
%>

<%
Const G_CON_YOTEI_LIST_CODE = 0	'社員CD
Const G_CON_YOTEI_LIST_NAME = 1	'氏名
Const G_CON_YOTEI_LIST_OUEN = 2	'応援ﾌﾗｸﾞ
Const G_CON_YOTEI_LIST_LEFT = 3	'ﾀｲﾑﾃｰﾌﾞﾙ最左列(1:出勤予定)
Const G_CON_YOTEI_LIST_MAX = 98	'最終行
%>

<%
Function cfGetShukkinYoteiList(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vDate, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名　　: Function cfGetShukkinYoteiList()
'*  機能概要　: 出勤予定者一覧取得処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  　　　　　: vDate      : 年月日
'*  　　　　　: rListCnt   : 取得ﾃﾞｰﾀ総数
'*  　　　　　: rListData  : 取得ﾃﾞｰﾀ
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*          　: Rev 14.5.9 日付切替区分対応 by 樋野
'*  　　      : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'************************************************************************
Dim xSql
Dim xFcKubun
Dim xFcKigyoCd
Dim xShiftStartTime
Dim xResult
Dim xCnt
Dim xIdxArray()
Dim xYesterday      '前日日付(vDate-1日)
Dim xNextday        '翌日日付(vDate+1日)
Dim xSystemDate     'サーバー日付
Dim xSystemTime     'サーバー時刻
Dim xChangeoverTime '日付切替時刻
Dim xChangeoverKbn  '日付切替区分

	'サーバー日付を取得
	If Not csGetServerDate(xSystemDate) Then
		cfGetShukkinYoteiList = SQL_NG
		Exit Function
	End If
	xSystemTime = Format(xSystemDate,"hh:nn")
	xSystemTime = Left(xSystemTime, 3) & "00"
	xSystemDate = Format(xSystemDate,"yyyy/mm/dd")

    '日付切替時間・日付切替区分を取得
	Select Case cfGetKintaiMaster_ChangeoverTime(vKigyoCode, xCnt, xIdxArray)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Exit Function
	End Select
	xChangeoverTime = xIdxArray(0,0)
	xChangeoverKbn  = Cstr(xIdxArray(1,0))	
	
    '前日日付取得
    xYesterday = DateAdd("d", -1, vDate)
    xYesterday = Format(xYesterday, "yyyy/mm/dd")

    '翌日日付
    xNextday = DateAdd("d", 1, vDate)
    xNextday = Format(xNextday, "yyyy/mm/dd")


	'M_ｼﾌﾄ基本を検索する企業CDを取得
	If Not cfSetFcKigyoCode(vKigyoCode, vTenpoCode, xFcKubun, xFcKigyoCd) Then
		cfGetShukkinYoteiList = SQL_NG
		Exit Function
	End If
	
	'M_ｼﾌﾄ基本を取得
	xSql = ""
	xSql = xSql & " SELECT 開始時間 "
	xSql = xSql & "   FROM M_ｼﾌﾄ基本 "
	xSql = xSql & "  WHERE 企業CD = " & xFcKigyoCd
	Select Case cfGetSearchData(xSql, xShiftStartTime, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetShukkinYoteiList(vbs_shift.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			cfGetShukkinYoteiList = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetShukkinYoteiList = SQL_NG
			Exit Function
	End Select

	xSql = ""
	xSql = xSql & " SELECT E_人員配置F.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , CASE WHEN "
	xSql = xSql & "             CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode
	xSql = xSql & "                  THEN 0 "
	xSql = xSql & "                  ELSE 1 END AS 応援区分 "
    If xChangeoverTime = "00:00" Then
        '日付切替時間が"00:00"の場合
        xSql = xSql & "      , CASE WHEN (E_人員配置F.年月日 = '" & vDate & "' AND E_人員配置F.出勤時間 < '" & xSystemTime & "') OR E_人員配置F.年月日 = '" & xYesterday & "' THEN '" & xSystemTime & "' ELSE E_人員配置F.出勤時間 END AS 出勤時間 "
        xSql = xSql & "      , CASE WHEN (E_人員配置F.年月日 = '" & xNextday & "'"
        xSql = xSql & "                     AND CASE WHEN E_人員配置F.退勤時間 = '00:00'"
        xSql = xSql & "                             THEN CASE WHEN E_人員配置F.出勤時間 > E_人員配置F.退勤時間 THEN '48:00' ELSE '24:00' END "
        xSql = xSql & "                             ELSE CASE WHEN E_人員配置F.出勤時間 > E_人員配置F.退勤時間 THEN CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                             END > '" & xSystemTime & "'"
        xSql = xSql & "                     ) "
        xSql = xSql & "               OR (E_人員配置F.年月日 = '" & vDate & "' AND E_人員配置F.出勤時間 > CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END AND E_人員配置F.退勤時間 > '" & xSystemTime & "') "
        xSql = xSql & "             THEN '" & xSystemTime & "' ELSE E_人員配置F.退勤時間 END AS 退勤時間 "
    Else
        xSql = xSql & "      , CASE WHEN ( "
        xSql = xSql & "                 E_人員配置F.年月日 = '" & vDate & "' "
        xSql = xSql & "                 AND E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                         CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END "
        xSql = xSql & "                         ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                         END "
        
        xSql = xSql & "                 AND NOT (E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                         END <= "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END) "

        xSql = xSql & "                 ) OR E_人員配置F.年月日 = '" & xYesterday & "'"
        xSql = xSql & "             THEN '" & xSystemTime & "'"
        xSql = xSql & "             ELSE E_人員配置F.出勤時間"
        xSql = xSql & "             END AS 出勤時間 "
        xSql = xSql & "      , CASE WHEN ( "
        xSql = xSql & "                 E_人員配置F.年月日 = '" & xNextday & "' "
        xSql = xSql & "                 AND E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                         CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END "
        xSql = xSql & "                         ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                         END "
        xSql = xSql & "                 ) OR ("
        xSql = xSql & "                 E_人員配置F.年月日 = '" & vDate & "' "
        xSql = xSql & "                 AND (E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                         CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END "
        xSql = xSql & "                         ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                         END) "
        
        xSql = xSql & "                 AND (E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                         END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                         CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END "
        xSql = xSql & "                         ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                         END) "

        xSql = xSql & "                 AND (E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                         END <= "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                         ELSE '" & xSystemTime & "'"
        xSql = xSql & "                         END) "
        xSql = xSql & "                 ) OR ( "
        xSql = xSql & "                 E_人員配置F.年月日 = '" & xYesterday & "'"
        xSql = xSql & "                 AND E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                             CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END "
        xSql = xSql & "                         ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                         END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                         CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END "
        xSql = xSql & "                         ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"
        xSql = xSql & "                         END <= "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                         THEN CASE WHEN '" & xSystemTime & "' = '00:00' THEN '24:00' ELSE '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "' END"
        xSql = xSql & "                         ELSE CASE WHEN '" & xSystemTime & "' = '00:00' THEN '24:00' ELSE '" & xSystemTime & "' END "
        xSql = xSql & "                         END "
        xSql = xSql & "                 )"
        xSql = xSql & "             THEN '" & xSystemTime & "'"
        xSql = xSql & "             ELSE E_人員配置F.退勤時間"
        xSql = xSql & "             END AS 退勤時間 "
    End If
	xSql = xSql & "      , E_人員配置F.年月日"
	xSql = xSql & "      , '" & xChangeoverTime & "' AS 切替時間" 
	xSql = xSql & "      , DATEDIFF(DAY, E_人員配置F.年月日, '" & vDate & "') AS 日付区分" 
	xSql = xSql & "   FROM E_人員配置F "
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & "   LEFT JOIN M_従業員別応援先店舗 "
	xSql = xSql & "     ON E_人員配置F.企業CD = M_従業員別応援先店舗.企業CD "
	xSql = xSql & "    AND E_人員配置F.社員CD = M_従業員別応援先店舗.社員CD "
	xSql = xSql & "   LEFT JOIN (SELECT 企業CD "
	xSql = xSql & "                   , 社員CD "
	xSql = xSql & "                   , 年月日 "
	xSql = xSql & "                   , MIN(CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftStartTime & "'"
	xSql = xSql & "                              THEN CONVERT(varchar,CONVERT(int,LEFT(出勤時間,2)) + 24) + ':' + RIGHT(出勤時間,2) "
	xSql = xSql & "                              ELSE 出勤時間 END) AS 最小出勤時間 "
	xSql = xSql & "                FROM E_人員配置F "
	xSql = xSql & "               WHERE 労働時間 > 0 "
	xSql = xSql & "               GROUP BY 企業CD "
	xSql = xSql & "                      , 社員CD "
	xSql = xSql & "                      , 年月日) MIN_出勤時間 "
	xSql = xSql & "     ON E_人員配置F.企業CD = MIN_出勤時間.企業CD "
	xSql = xSql & "    AND E_人員配置F.社員CD = MIN_出勤時間.社員CD "
	xSql = xSql & "    AND E_人員配置F.年月日 = MIN_出勤時間.年月日 "
	'WHERE(E_人員配置Fの条件)
	xSql = xSql & "  WHERE E_人員配置F.企業CD = " & vKigyoCode
	xSql = xSql & "    AND E_人員配置F.店舗CD = " & vTenpoCode
    If xChangeoverTime = "00:00" Then
        '日付切替時間が"00:00"の場合
        xSql = xSql & "    AND (   (E_人員配置F.年月日 = '" & vDate & "'"
        xSql = xSql & "                 AND E_人員配置F.出勤時間 > CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END)"    '当日分かつ、日付切替時間跨ぎデータ
        xSql = xSql & "         OR (E_人員配置F.年月日 = '" & vDate & "'"
        xSql = xSql & "                 AND CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END > '" & xSystemTime & "'"
        xSql = xSql & "                 AND CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END <= '24:00')"                '当日分かつ、退勤時間がログイン時間以上～日付切替時間以下データ
        xSql = xSql & "         OR (E_人員配置F.年月日 = '" & xYesterday & "'"
        xSql = xSql & "                 AND E_人員配置F.出勤時間 > CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END"    
        xSql = xSql & "                 AND E_人員配置F.退勤時間 > '" & xSystemTime & "')"                                                                  '前日分かつ、日付切替時間跨ぎデータかつ退勤時間がログイン時間より大きい
        xSql = xSql & "         OR (E_人員配置F.年月日 = '" & xNextday & "'"
        xSql = xSql & "                 AND E_人員配置F.出勤時間 >= '00:00' AND E_人員配置F.出勤時間 < '" & xSystemTime & "'))"                             '翌日分かつ、出勤時間が日付切替時間以上～ログイン時間未満
    Else
        '上記以外
        xSql = xSql & "    AND (   (E_人員配置F.年月日 = '" & vDate & "'"    '当日分かつ、日付切替時間跨ぎデータ
        xSql = xSql & "                 AND E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                 	    END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                 	    END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                 	        CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END"
        xSql = xSql & "                 		ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		END "
        xSql = xSql & "             ) "
        xSql = xSql & "         OR (E_人員配置F.年月日 = '" & vDate & "'"    '当日分かつ、退勤時間がログイン時間以上～日付切替時間以下データ
        xSql = xSql & "                 AND '" & xSystemTime & "' <= "
        xSql = xSql & "                     CASE WHEN '" & xSystemTime & "' > "
        xSql = xSql & "                 	        CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END"
        xSql = xSql & "                 		ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN '" & xSystemTime & "' > "
        xSql = xSql & "                 	        CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END"
        xSql = xSql & "                 		ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		END <= "
        xSql = xSql & "                     CASE WHEN '" & xSystemTime & "' >= '" & xChangeoverTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                 	    END "
        xSql = xSql & "             ) "
        xSql = xSql & "         OR (E_人員配置F.年月日 = '" & xYesterday & "'"    '前日分かつ、日付切替時間跨ぎデータ
        xSql = xSql & "                 AND E_人員配置F.出勤時間 < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                 	    END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xChangeoverTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xChangeoverTime, 2)) + 24) & Right(xChangeoverTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xChangeoverTime & "'"
        xSql = xSql & "                 	    END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xSystemTime & "'"
        xSql = xSql & "                 	    END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > '" & xSystemTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xSystemTime & "'"
        xSql = xSql & "                 	    END < "
        xSql = xSql & "                     CASE WHEN E_人員配置F.出勤時間 > "
        xSql = xSql & "                 	        CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		THEN CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '48:00' ELSE CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.退勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.退勤時間, 2) END"
        xSql = xSql & "                 		ELSE CASE WHEN E_人員配置F.退勤時間 = '00:00' THEN '24:00' ELSE E_人員配置F.退勤時間 END "
        xSql = xSql & "                 		END "
        xSql = xSql & "             ) "
        xSql = xSql & "         OR (E_人員配置F.年月日 = '" & xNextday & "'"    '翌日分データ
        xSql = xSql & "                 AND '" & xChangeoverTime & "' <= "
        xSql = xSql & "                     CASE WHEN '" & xChangeoverTime & "' > E_人員配置F.出勤時間"
        xSql = xSql & "                 		THEN CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.出勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.出勤時間, 2)"
        xSql = xSql & "                 		ELSE E_人員配置F.出勤時間 "
        xSql = xSql & "                 		END "
        xSql = xSql & "                 AND "
        xSql = xSql & "                     CASE WHEN '" & xChangeoverTime & "' > E_人員配置F.出勤時間"
        xSql = xSql & "                 		THEN CONVERT(VARCHAR,CONVERT(INT,LEFT(E_人員配置F.出勤時間, 2)) + 24) + ':' + RIGHT(E_人員配置F.出勤時間, 2)"
        xSql = xSql & "                 		ELSE E_人員配置F.出勤時間 "
        xSql = xSql & "                 		END < "
        xSql = xSql & "                     CASE WHEN '" & xChangeoverTime & "' > '" & xSystemTime & "'"
        xSql = xSql & "                 		THEN '" & CStr(CInt(Left(xSystemTime, 2)) + 24) & Right(xSystemTime, 3) & "'"
        xSql = xSql & "                 	    ELSE '" & xSystemTime & "'"
        xSql = xSql & "                 	    END "
        xSql = xSql & "             )) "
    End If

	xSql = xSql & "    AND E_人員配置F.労働時間 > 0 "
	'WHERE(社員情報の条件)
	xSql = xSql & "    AND M_社員.入社年月日 <= '" & DateAdd("d", 7, vDate) & "'"
	xSql = xSql & "    AND (  M_社員.退社年月日 >= '" & DateAdd("d", -7, vDate) & "'"
	xSql = xSql & "        OR M_社員.退社年月日 = '' ) "
	xSql = xSql & "    AND (  CASE WHEN M_社員.新店舗開始日 > '" & vDate & "'"
	xSql = xSql & "                THEN M_社員.店舗CD "
	xSql = xSql & "                ELSE M_社員.新店舗CD "
	xSql = xSql & "           END = " & vTenpoCode
	xSql = xSql & "        OR (    M_社員.応援区分 = 1 "
	xSql = xSql & "            AND CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NOT NULL "
	xSql = xSql & "                     THEN M_従業員別応援先店舗.応援先店舗CD "
	xSql = xSql & "                     ELSE " & vTenpoCode
	xSql = xSql & "                END "
	xSql = xSql & "                IN (" & vTenpoCode & ")"
	xSql = xSql & "           )"
	xSql = xSql & "        ) "
	'ORDER BY
	xSql = xSql & " ORDER BY  "
	xSql = xSql & "          CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN 0 "
	xSql = xSql & "               ELSE 1 END "
	xSql = xSql & "        , CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.社員区分 "
	xSql = xSql & "               ELSE 1 END "
	xSql = xSql & "        , CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN  "
	xSql = xSql & "                    CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.部署CD ELSE M_社員.新部署CD END "
	xSql = xSql & "               ELSE 1 END "
	xSql = xSql & "        , CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.社員CD "
	xSql = xSql & "               ELSE 1 END "
	xSql = xSql & "        , CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN '0' "
	xSql = xSql & "               ELSE M_社員.ｶﾅ氏名 END "	
	xResult = cfMkArraySearchData(xSql, rListCnt, rListData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetShukkinYoteiList(vbs_shift.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し

	End Select

	cfGetShukkinYoteiList = xResult

End Function
%>

<%
Sub csSetYoteiListArray(ByVal vMotoData(), ByVal vMotoCnt, ByVal vShainIdx, ByVal vShimeiIdx, ByVal vOuenIdx, ByVal vFromIdx, ByVal vToIdx, _
                        ByVal vKijunHour, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名　　: Sub csSetYoteiListArray()
'*  機能概要　: 出勤予定者データを配列化処理
'*  引数　　　: vMotoData  : 元となるデータ
'*  　　　　　: vMotoCnt   : 元となるデータ総数
'*  　　　　　: vShainIdx  : 社員CDの列番号
'*  　　　　　: vShimeiIdx : 氏名の列番号
'*  　　　　　: vOuenIdx   : 応援ﾌﾗｸﾞの列番号
'*  　　　　　: vFromIdx   : 出勤時間の列番号
'*  　　　　　: vToIdx     : 退勤時間の列番号
'*  　　　　　: vKijunHour : 
'*  　　　　　: rListCnt   : 求めるデータ総数
'*  　　　　　: rListData  : 求めるデータ配列
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xRow
Dim xBackCode
Dim xColFrom
Dim xColTo

	'データ件数初期化
	rListCnt = 0

	If vMotoCnt > 0 Then
	'データ件数がある場合

		'初期化
		xBackCode = 0
		xRow      = -1
		'ループ開始
		For xIdx = 0 To Ubound(vMotoData,2)
			If CStr(vMotoData(vShainIdx, xIdx)) <> CStr(xBackCode) Then
				'社員CDでブレイク
				xRow = xRow + 1
				rListCnt = rListCnt + 1
				Redim Preserve rListData(G_CON_YOTEI_LIST_MAX, xRow)
				rListData(G_CON_YOTEI_LIST_CODE, xRow) = vMotoData(vShainIdx, xIdx)		'社員CD
				rListData(G_CON_YOTEI_LIST_NAME, xRow) = vMotoData(vShimeiIdx, xIdx)	'氏名
				rListData(G_CON_YOTEI_LIST_OUEN, xRow) = vMotoData(vOuenIdx, xIdx)		'応援ﾌﾗｸﾞ[0:自店舗 1:他店舗]
			End If

			xColFrom = cfGetCol(vMotoData(vFromIdx, xIdx),afTime(vKijunHour),G_CON_YOTEI_LIST_LEFT)	'開始列
			xColTo   = cfGetCol(vMotoData(vToIdx, xIdx),afTime(vKijunHour),G_CON_YOTEI_LIST_LEFT)	'終了列
			'ﾀｲﾑﾃｰﾌﾞﾙ設定
			If Not(CInt(vMotoData(7, xIdx)) = 1 and xColFrom = xColTo) Then
    			Call cfSetTimeTbl2(xColFrom, xColTo, rListData, 1, xRow, G_CON_YOTEI_LIST_LEFT)
    		End If

			xBackCode = CStr(vMotoData(vShainIdx, xIdx))
		Next

	End If

End Sub

%>