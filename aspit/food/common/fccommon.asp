<!-- Revision 10.2.8 javascript-->
<%
'************************************************************************
'*  ファイル名　　: fcjavascript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: FCジー、ザー、SVR情報取得
'*  備考　　　　　:
'*  更新履歴　　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
%>

<%
Function cfGetKijunbi(vlngKigyoCd, rstrDateF, vblnSetsuzoku)
'************************************************************************
'*  関数名　　	: cfGetKijunbi() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: vlngKigyoCd  ：ログイン企業CD
'*      　　　	: (戻)rstrDateF：閉店店舗基準日
'*              : vblnSetsuzoku：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
	Dim xSql 
    Dim xTemp
	Dim xTempData()
	Dim xstrTempDay
	Dim xstrMonth
	Dim xstrDateT
	
	cfGetKijunbi = SQL_NG

	'本日月度の最終日取得(決算日より求める)
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & vlngKigyoCd
	Select Case cfMkArraySearchData(xSql,xTemp,xTempData,vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE,SQL_DATA_DEL
		cfGetKijunbi = SQL_DATA_NONE
		Exit Function
	End Select
	
	xstrTempDay=cfSetDatetime

	Call csGetGetudo(xstrTempDay,xTempData(0,0),xTempData(1,0),xstrMonth)	'月度取得
	Call csGetGetudoDate(xstrMonth,xTempData(0,0),xTempData(1,0),rstrDateF,xstrDateT) '月度開始日取得
	
	cfGetKijunbi = SQL_SUCCESS
End Function
%>

<%
Function cfGetTenpo(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpo() 
'*  版数　　　  : 001
'*  機能概要　  : 店舗配列を取得 ※通常機能(PGIDの末尾が"0")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 4:配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'*  更新履歴　　: 2010/03/25 Rev 10.3.25 店舗区分　配送追加 by 田中
'************************************************************************
    Dim xSql				'SQL文

	cfGetTenpo = SQL_NG
	
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗詳細"
    xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd  
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & "   AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & "   AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	Case "4" '配送
		xSql = xSql & "   AND M_店舗.店舗区分 = 2 "		
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & vstrDateF & "'"
	xSql = xSql & " ORDER BY 店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpo = SQL_DATA_NONE
		Exit Function
	End Select
	
	cfGetTenpo = SQL_SUCCESS
End Function
%>

<%
Function cfGetTenpo_withNoSelect(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpo_withNoSelect() 
'*  版数　　　  : 001
'*  機能概要　  : 店舗配列を取得(選択無し) ※通常機能(PGIDの末尾が"0")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/03/19 Rev 10.2.8 新規登録 by 鈴木
'************************************************************************
    Dim xSql				'SQL文

	cfGetTenpo_withNoSelect = SQL_NG
	
	xSql = ""
	xSql = xSql & "SELECT 0 AS 店舗CD"
	xSql = xSql & "     , '選択なし' AS 店舗名称"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗詳細"
    xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd  
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & "   AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & "   AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & vstrDateF & "'"
	xSql = xSql & " ORDER BY 店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpo_withNoSelect = SQL_DATA_NONE
		Exit Function
	End Select
	
	cfGetTenpo_withNoSelect = SQL_SUCCESS
End Function
%>

<%
Function cfGetKigyoR(vlngKigyoCd, vstrDateF, vTenpoKbn, rlngKigyoCnt, rstrKigyoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　	: Function cfGetKigyoR() 
'*  版数　　　	: 001
'*  機能概要　	: ザー企業配列を取得 ※ジー機能(PGIDの末尾が"1")で使用
'*  引数　　　	: vlngKigyoCd      ：ログイン企業CD
'*      　　　	: vstrDateF        ：閉店店舗基準日
'*      　　　	: vTenpoKbn        ：選択なし：有  0:店舗  1:店舗・本部  2:店舗・配送  3:本部・配送 引数無：全て  
'*      　　　	:                  ：選択なし：無 10:店舗 11:店舗・本部 12:店舗・配送 13:本部・配送 20：全て  
'*      　　　	: (戻)rlngKigyoCnt ：企業データ配列数
'*      　　　	: (戻)rstrKigyoData：企業データ配列
'*              : vblnSetsuzoku    ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'*  更新履歴　　: 2010/04/18 Rev 10.4.18  選択なしの有無を追加 by miyamoto
'************************************************************************
	Dim xSql 
	
	cfGetKigyoR = SQL_NG
	
	'SQL文作成
	Select Case CStr(vTenpoKbn)
	Case "10","11","12","13","20"
		xSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
	Case else
		xSql = "SELECT 0,'選択なし' FROM M_企業 WHERE 企業CD=" & vlngKigyoCd
		xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
	End Select
	xSql = xSql & " INNER JOIN (SELECT M_店舗.企業CD FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0","10" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1","11" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2","12" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3","13" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	'xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	'xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	'xSql = xSql & " ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " GROUP BY M_店舗.企業CD) FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正"
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	Select Case cfMkArraySearchData(xSql,rlngKigyoCnt,rstrKigyoData,vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE,SQL_DATA_DEL
		cfGetKigyoR = SQL_DATA_NONE
		Exit Function
	End Select
	
	cfGetKigyoR = SQL_SUCCESS
End Function
%>

<%
Function cfGetTenpoR(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpoR() 
'*  版数　　　  : 001
'*  機能概要　  : ザー店舗配列を取得 ※ジー機能(PGIDの末尾が"1")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
    Dim xSql				'SQL文

	cfGetTenpoR = SQL_NG

	xSql = "SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称 "
	xSql = xSql & "FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称 "
	xSql = xSql & "FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " ORDER BY 1,2"
	
	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpoR = SQL_DATA_NONE
		Exit Function
	End Select
	
	cfGetTenpoR = SQL_SUCCESS
End Function
%>

<%
Function cfGetKigyoE(vlngKigyoCd, vstrDateF, vTenpoKbn, rlngKigyoCnt, rstrKigyoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　	: Function cfGetKigyoE() 
'*  版数　　　	: 001
'*  機能概要　	: ジー企業配列を取得 ※ザー機能(PGIDの末尾が"2")で使用
'*  引数　　　	: vlngKigyoCd        ：ログイン企業CD
'*      　　　	: vstrDateF          ：閉店店舗基準日
'*      　　　	: vTenpoKbn		     ：選択なし：有  0:店舗  1:店舗・本部  2:店舗・配送  3:本部・配送 引数無：全て  
'*      　　　	:					 ：選択なし：無 10:店舗 11:店舗・本部 12:店舗・配送 13:本部・配送 20：全て  
'*      　　　	: (戻)rlngKigyoCnt   ：企業データ配列数
'*      　　　	: (戻)rstrKigyoData  ：企業データ配列
'*              : vblnSetsuzoku      ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'*  更新履歴　　: 2010/04/18 Rev 10.4.18  選択なしの有無を追加 by miyamoto
'************************************************************************
	Dim xSql 
	
	cfGetKigyoE = SQL_NG
	
	'SQL文作成
	xSql = ""
	Select Case CStr(vTenpoKbn)
	Case "10","11","12","13","20"
	Case else
		xSql = xSql & "SELECT 0 AS 企業CD"
		xSql = xSql & "     , '選択なし' AS 企業略称"
		xSql = xSql & "     , -99 AS 表示順"
		xSql = xSql & " UNION "
	End Select
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , '(自企業)' AS 企業略称"
	xSql = xSql & "     , 0 AS 表示順"
	xSql = xSql & "  FROM M_企業" 
	xSql = xSql & " WHERE M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , M_企業.企業CD AS 表示順"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT M_店舗.企業CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗詳細"
	xSql = xSql & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_企業修正"
	xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & "         WHERE M_店舗.FCｻﾞｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0","10" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1","11" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2","12" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3","13" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	'xSql = xSql & "           AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	'xSql = xSql & "                     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	'xSql = xSql & "                     ELSE '9999/99/99' END) >= '" & vstrDateF & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               M_店舗.企業CD"
	xSql = xSql & "       ) FC_店舗"
	xSql = xSql & "    ON M_企業.企業CD = FC_店舗.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正" 
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql, rlngKigyoCnt, rstrKigyoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE,SQL_DATA_DEL
		cfGetKigyoE = SQL_DATA_NONE
		Exit Function
	End Select
	
	cfGetKigyoE = SQL_SUCCESS
End Function
%>

<%
Function cfGetTenpoE(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpoE() 
'*  版数　　　  : 001
'*  機能概要　  : ジー店舗配列を取得 ※ザー機能(PGIDの末尾が"2")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
    Dim xSql

	cfGetTenpoE = SQL_NG
	
	xSql = ""
	'"選択なし"分
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	'通常分
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , 0 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , M_店舗.企業CD AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順1"
	xSql = xSql & "     , 表示順2"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"

	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpoE = SQL_DATA_NONE
		Exit Function
	End Select

	cfGetTenpoE = SQL_SUCCESS
End function
%>



<%
Function cfGetTenpoSVR(vlngKigyoCd, vstrSvrUserId, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpoSVR() 
'*  版数　　　  : 001
'*  機能概要　  : 担当店舗配列を取得 ※SVR機能(PGIDの末尾が"3")で使用
'*  引数　　　	: vlngKigyoCd            ：ログイン企業CD
'*      　　　	: vstrSvrUserId          ：ログインユーザID
'*      　　　	: vstrDateF              ：閉店店舗基準日
'*      　　　	: vTenpoKbn              ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt   ：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData      ：店舗データ配列
'*              : vblnSetsuzoku          ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
    Dim xSql

	cfGetTenpoSVR = SQL_NG

	xSql = ""
	xSql = xSql & "SELECT Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & "            THEN M_店舗.店舗名称"
	xSql = xSql & "            ELSE M_店舗.店舗名称 + '(' + M_企業.企業略称 + ')'"
	xSql = xSql & "        END AS 店舗名称"
	xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_企業.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & "			THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
	xSql = xSql & "			ELSE Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) END AS 店舗CD "
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_SVR担当店舗"
	xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " WHERE M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " WHERE ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " WHERE ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " WHERE ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "            ELSE '9999/99/99' END >= '" & vstrDateF & "'"
	xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & vlngKigyoCd
	xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & vstrSvrUserId & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , M_店舗.店舗CD"
	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpoSVR = SQL_DATA_NONE
		Exit Function
	End Select

	cfGetTenpoSVR = SQL_SUCCESS
End Function
%>



<%
Function cfGetTenpoSVR_withNoSelect(vlngKigyoCd, vstrSvrUserId, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpoSVR_withNoSelect() 
'*  版数　　　  : 001
'*  機能概要　  : 担当店舗配列を取得(選択なし) ※SVR機能(PGIDの末尾が"3")で使用
'*  引数　　　	: vlngKigyoCd            ：ログイン企業CD
'*      　　　	: vstrSvrUserId          ：ログインユーザID
'*      　　　	: vstrDateF              ：閉店店舗基準日
'*      　　　	: vTenpoKbn              ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt   ：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData      ：店舗データ配列
'*              : vblnSetsuzoku          ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
    Dim xSql

	cfGetTenpoSVR_withNoSelect = SQL_NG

	xSql = ""
	xSql = xSql & "SELECT '0' AS 店舗CD"
	xSql = xSql & "     , '選択なし' AS 店舗名称"
	xSql = xSql & "     , -99 AS 表示順"
	xSql = xSql & "     , '0'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & "            THEN M_店舗.店舗名称"
	xSql = xSql & "            ELSE M_店舗.店舗名称 + '(' + M_企業.企業略称 + ')'"
	xSql = xSql & "        END AS 店舗名称"
	xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_企業.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & vlngKigyoCd
	xSql = xSql & "			   THEN '00000000'"
	xSql = xSql & "			   ELSE Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "        END + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_SVR担当店舗"
	xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " WHERE M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " WHERE ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " WHERE ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " WHERE ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "            ELSE '9999/99/99' END >= '" & vstrDateF & "'"
	xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & vlngKigyoCd
	xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & vstrSvrUserId & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , 店舗CD"
	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpoSVR_withNoSelect = SQL_DATA_NONE
		Exit Function
	End Select

	cfGetTenpoSVR_withNoSelect = SQL_SUCCESS
End Function
%>


<%
Function cfGetTenpoCSV(vlngKigyoCd, vstrLogonId, vTenpoKbn, vintFCKbn, rstrTenpoCSV, vblnSQuart, vblnHeiten, vstrDateF, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpoCSV() 
'*  版数　　　  : 001
'*  機能概要　  : 店舗CSVを取得
'*  引数　　　	: vlngKigyoCd	：ﾛｸﾞｵﾝ企業CD
'*				: vstrLogonId	：ﾛｸﾞｵﾝﾕｰｻﾞID
'*      　　　	: vTenpoKbn		：店舗区分(0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て)
'*              : vintFCKbn		：FC区分(0:通常 1:ｼﾞｰ機能 2:ｻﾞｰ機能 3:SVR機能)
'*      　　　	: rstrTenpoCSV	：(OUT)店舗データCSV
'*              : vblnSQuart	：ｼﾝｸﾞﾙｸｫｰﾄﾌﾗｸﾞ(True:ｼﾝｸﾞﾙｸｫｰﾄで囲む False:囲まない)
'*              : vblnHeiten	：閉店店舗ﾌﾗｸﾞ(True:閉店店舗含む False:閉店店舗含まない)
'*              : vstrDateF		：店店舗基準日
'*              : vblnSetsuzoku	：DB接続ﾌﾗｸﾞ(True:接続要 False:接続不要)
'*  戻り値　　	: True:成功 False:失敗
'*  備考　　　	: 
'*  更新履歴　　: 2010/03/19 Rev 10.2.8 新規登録 by 鈴木
'************************************************************************
	Dim xIdx
    Dim xSql
    Dim xarrTempDataTbl()
    Dim xintTempDataCnt

	cfGetTenpoCSV = False
	
	rstrTenpoCSV = ""
	
	xSql = ""
	Select Case CInt(Trim(CStr(vintFCKbn)))
		Case 0	'通常機能
			xSql = xSql & "SELECT M_店舗.店舗CD"
		Case Else
			xSql = xSql & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
			xSql = xSql & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	End Select
	xSql = xSql & "  FROM M_店舗 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗詳細"
    xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	Select Case CInt(Trim(CStr(vintFCKbn)))
		Case 0	'通常機能
			xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
		Case 1	'ｼﾞｰ機能
			xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & vlngKigyoCd
		Case 2	'ｻﾞｰ機能
			xSql = xSql & " WHERE (   M_店舗.企業CD = " & vlngKigyoCd
			xSql = xSql & "        OR FCｻﾞｰ企業CD = " & vlngKigyoCd
			xSql = xSql & "       )"
		Case 3	'SVR機能
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_SVR担当店舗"
			xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & vlngKigyoCd
			xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & vstrLogonId & "'"
	End Select
	Select Case Trim(CStr(vTenpoKbn))
		Case "0"	'店舗
			xSql = xSql & "   AND M_店舗.店舗区分 = 0 "
		Case "1"	'店舗+本部
			xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
		Case "2"	'店舗+配送
			xSql = xSql & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
		Case "3"	'本部+配送
			xSql = xSql & "   AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	If vblnHeiten = False Then
		'閉店店舗を含まない場合
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & vstrDateF & "'"
	End If
	xSql = xSql & " ORDER BY 店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, vblnSetsuzoku)
		Case SQL_NG
			Exit Function
	End Select
	
	'CSV化
	If xintTempDataCnt > 0 Then
		For xIdx = 0 To xintTempDataCnt - 1
			If rstrTenpoCSV <> "" Then
				rstrTenpoCSV = rstrTenpoCSV & ","
			End If
			If vblnSQuart Then
				rstrTenpoCSV = rstrTenpoCSV & "'" & xarrTempDataTbl(0, xIdx) & "'"
			Else
				rstrTenpoCSV = rstrTenpoCSV & xarrTempDataTbl(0, xIdx)
			End If
		Next
	End If
	
	cfGetTenpoCSV = True
End Function
%>
