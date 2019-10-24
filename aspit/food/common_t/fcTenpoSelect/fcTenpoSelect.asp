<!-- fcTenpoSelect.asp Rev 11.5.6 -->

<%
'************************************************************************
'*  モジュール名	: fcTenpoSelect.asp
'*  版数			: 001
'*  機能概要		: includeされるファイルを一括で呼び出す
'*  備考			: 
'*  更新履歴		: 2011/05/06 Ver 001 版数を001とする By 鈴木
'************************************************************************
	'■変数定義
	Dim agintFcTenpoSelect_Mode
	Dim agstrFcTenpoSelect_LogonKigyoCd
	Dim agstrFcTenpoSelect_LogonUserId
	Dim agstrFcTenpoSelect_KitenDay
	Dim agintFcTenpoSelect_TenpoKbn
	Dim agintFcTenpoSelect_LogonTenpoIndex
	'企業SELECTリスト配列
	' 列0 : 企業CD
	' 列1 : 表示企業名称
	' 列2 : SELECTのVALUE値
	Dim agarrFcTenpoSelect_KigyoSelectList()
%>

<%
Function cfGetTargetMasterTableName(xintMode)
'************************************************************************
'*  関数名		: Function cfCheckTenpoListMasterTable() 
'*  版数		: 001
'*  機能概要	: 表示店舗一覧を保持するテーブル名称を取得する
'*  引数		: xintMode : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*  戻り値		: テーブル名文字列
'*  備考		: 
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
'************************************************************************
	cfGetTargetMasterTableName = ""
	Select Case CStr(xintMode)
		Case "0"
			cfGetTargetMasterTableName = "MT_店舗選択表示"
		Case "1"
			cfGetTargetMasterTableName = "MT_店舗選択表示_See"
		Case "2"
			cfGetTargetMasterTableName = "MT_店舗選択表示_Sor"
		Case "3"
			cfGetTargetMasterTableName = "MT_店舗選択表示_Svr"
	End Select
End Function
%>


<%
Function cfCheckTenpoListMasterTable(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xstrKitenDay, xintTenpoKbn)
'************************************************************************
'*  関数名		: Function cfCheckTenpoListMasterTable() 
'*  版数		: 001
'*  機能概要	: 表示店舗一覧のマスタテーブルをチェックし、必要な場合はデータ登録を行う。
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : ログオン店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xstrKitenDay     : 基点日
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*  戻り値		: SQL_SUCCESS:処理成功、SQL_DATA_NONE:データ無し、SQL_NG:DBエラー
'*  備考		: 
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTableName
	Dim xblnFlgMstExsist
	Dim xblnFlgMstUpdated
	Dim xTempTbl()
	Dim xTempCnt
	
	cfCheckTenpoListMasterTable = SQL_NG
	
	'変数初期化
	xblnFlgMstExsist                = False
	xblnFlgMstUpdated               = False
	xTableName                      = cfGetTargetMasterTableName(xintMode)
	agintFcTenpoSelect_Mode         = CInt(xintMode)
	agstrFcTenpoSelect_LogonKigyoCd = xstrLogonKigyoCd
	agstrFcTenpoSelect_LogonUserId  = xstrLogonUserId
	agstrFcTenpoSelect_KitenDay     = xstrKitenDay
	agintFcTenpoSelect_TenpoKbn     = CInt(xintTenpoKbn)
	
	'---------------------------------------------
	' 表示店舗マスタ存在チェック
	'---------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT TOP 1 *"
	xSql = xSql & "  FROM " & xTableName
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xintMode = 3 Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfCheckTenpoListMasterTable(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")
			Exit Function
		Case SQL_SUCCESS
			xblnFlgMstExsist = True
	End Select
	
	'---------------------------------------------
	' 企業・店舗マスタ更新チェック
	'---------------------------------------------
	If (xblnFlgMstExsist = True) Then
		xSql = ""
		xSql = xSql & "SELECT TOP 1 WK_表示店舗ﾘｽﾄ.*"
		xSql = xSql & "  FROM (SELECT 表示企業CD AS 企業CD"
		xSql = xSql & "             , 表示店舗CD AS 店舗CD"
		xSql = xSql & "             , 更新日付"
		xSql = xSql & "          FROM " & xTableName
		xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		If xintMode = 3 Then
			xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
		End If
		xSql = xSql & "       ) WK_表示店舗ﾘｽﾄ"
		xSql = xSql & "  FULL JOIN"
		xSql = xSql & "       (" & cfGetTenpoSelectSqlSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId)
		xSql = xSql & "       ) WK_最新店舗ﾘｽﾄ"
		xSql = xSql & "    ON WK_表示店舗ﾘｽﾄ.企業CD = WK_最新店舗ﾘｽﾄ.企業CD"
		xSql = xSql & "   AND WK_表示店舗ﾘｽﾄ.店舗CD = WK_最新店舗ﾘｽﾄ.店舗CD"
		xSql = xSql & " WHERE (   WK_表示店舗ﾘｽﾄ.更新日付 < WK_最新店舗ﾘｽﾄ.更新日付"
		xSql = xSql & "        OR WK_表示店舗ﾘｽﾄ.企業CD Is Null"
		xSql = xSql & "        OR WK_最新店舗ﾘｽﾄ.企業CD Is Null"
		xSql = xSql & "       )"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "cfCheckTenpoListMasterTable(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")
				Exit Function
			Case SQL_SUCCESS
				xblnFlgMstUpdated = True
		End Select
	End If
	
	'---------------------------------------------
	' 表示店舗マスタ登録処理実行
	'---------------------------------------------
	If (xblnFlgMstExsist = False) Or (xblnFlgMstUpdated = True) Then
		
		'////////// DELETE //////////
		xSql = ""
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM " & xTableName
		xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		If xintMode = 3 Then
			xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
		End If
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "cfCheckTenpoListMasterTable(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")
			Exit Function
		End If
		
		'////////// INSERT //////////
		xSql = ""
		xSql = xSql & "INSERT INTO " & xTableName
		xSql = xSql & "     ( ﾛｸﾞｵﾝ企業CD"
		If xintMode = 3 Then
			xSql = xSql & "     , ﾛｸﾞｵﾝﾕｰｻﾞID"
		End If
		xSql = xSql & "     , 表示順"
		xSql = xSql & "     , 表示企業CD"
		xSql = xSql & "     , 表示店舗CD"
		xSql = xSql & "     , 表示店舗区分"
		xSql = xSql & "     , 表示名称"
		xSql = xSql & "     , 表示切替日"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & "     ) "
		xSql = xSql & "SELECT " & xstrLogonKigyoCd
		If xintMode = 3 Then
			xSql = xSql & "     , '" & xstrLogonUserId & "'"
		End If
		xSql = xSql & "     , WK_店舗リスト.表示順"
		xSql = xSql & "     , WK_店舗リスト.企業CD"
		xSql = xSql & "     , WK_店舗リスト.店舗CD"
		xSql = xSql & "     , WK_店舗リスト.店舗区分"
		xSql = xSql & "     , WK_店舗リスト.表示名称"
		xSql = xSql & "     , WK_店舗リスト.表示切替日"
		xSql = xSql & "     , '" & xstrLogonUserId & "'"
		xSql = xSql & "     , '" & cfSetDatetime() & "'"
		xSql = xSql & "  FROM (" & cfGetTenpoSelectSqlSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId)
		xSql = xSql & "       ) WK_店舗リスト"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "cfCheckTenpoListMasterTable(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")
			Exit Function
		End If
		
	End If
	
	'---------------------------------------------
	' 表示企業リスト取得
	'---------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_TBL.表示企業CD"
	If xintMode = 2 Then
		xSql = xSql & "     , CASE WHEN WK_TBL.表示企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "            THEN '(自企業)'"
		xSql = xSql & "            ELSE M_企業.企業略称"
		xSql = xSql & "        END AS 企業略称"
	Else
		xSql = xSql & "     , M_企業.企業略称"
	End If
	xSql = xSql & "     , WK_TBL.表示企業CD"
	xSql = xSql & "  FROM " & xTableName & " WK_TBL"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON WK_TBL.表示企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xintMode = 3 Then
		xSql = xSql & "   AND WK_TBL.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	Select Case CStr(xintTenpoKbn)
		Case "0" '店舗
			xSql = xSql & "   AND WK_TBL.表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND WK_TBL.表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND WK_TBL.表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND WK_TBL.表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND WK_TBL.表示店舗区分 = 2"
	End Select
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_TBL.表示企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       Min(WK_TBL.表示順)"
	xSql = xSql & "     , WK_TBL.表示企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfCheckTenpoListMasterTable(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")
			Exit Function
		Case SQL_DATA_NONE
			cfCheckTenpoListMasterTable = SQL_DATA_NONE
			Exit Function
	End Select
	'配列作成
	For xIdx = 0 To UBound(xTempTbl, 2)
		Redim Preserve agarrFcTenpoSelect_KigyoSelectList(2, xIdx)
		agarrFcTenpoSelect_KigyoSelectList(0, xIdx) = Trim(CStr(xTempTbl(0, xIdx)))
		agarrFcTenpoSelect_KigyoSelectList(1, xIdx) = Trim(CStr(xTempTbl(1, xIdx)))
		agarrFcTenpoSelect_KigyoSelectList(2, xIdx) = Trim(CStr(xTempTbl(2, xIdx)))
	Next
	
	'---------------------------------------------
	' ログオン店舗のインデックスを取得
	'---------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 表示順"
	xSql = xSql & "  FROM " & xTableName & " WK_TBL"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xintMode = 3 Then
		xSql = xSql & "   AND WK_TBL.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	xSql = xSql & "   AND WK_TBL.表示企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND WK_TBL.表示店舗CD = " & xstrLogonTenpoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfCheckTenpoListMasterTable(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")
			Exit Function
		Case SQL_DATA_NONE
			agintFcTenpoSelect_LogonTenpoIndex = ""
		Case SQL_SUCCESS
			agintFcTenpoSelect_LogonTenpoIndex = Trim(CStr(xTempTbl(0,0)))
	End Select
	
	'正常終了
	cfCheckTenpoListMasterTable = SQL_SUCCESS
	
End Function
%>

<%
Function cfGetTenpoSelectSqlSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId)
'************************************************************************
'*  関数名		: Sub cfGetTenpoSelectSqlSubQuery()
'*  版数		: 001
'*  機能概要	: 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	
	xSql = ""
	Select Case Trim(CStr(xintMode))
		Case "0" '通常ログオン時
			xSql = xSql & "SELECT row_number() OVER (ORDER BY M_店舗.企業CD, M_店舗.店舗CD) AS 表示順"
			xSql = xSql & "     , M_店舗.企業CD"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗区分"
			xSql = xSql & "     , M_店舗.店舗名称 AS 表示名称"
			xSql = xSql & "     , (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
			xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) AS 表示切替日"
			xSql = xSql & "     , M_店舗.更新日付"
			xSql = xSql & "  FROM M_店舗  "
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_店舗詳細 "
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD "
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_企業修正 "
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD "
			xSql = xSql & " WHERE M_店舗.企業CD = " & xstrLogonKigyoCd
		Case "1" 'ジー本部ログオン時
			xSql = xSql & "SELECT row_number() OVER (ORDER BY M_店舗.企業CD, M_店舗.店舗CD) AS 表示順"
			xSql = xSql & "     , M_店舗.企業CD"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗区分"
			xSql = xSql & "     , M_店舗.店舗名称 AS 表示名称"
			xSql = xSql & "     , (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
			xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) AS 表示切替日"
			xSql = xSql & "     , M_店舗.更新日付"
			xSql = xSql & "  FROM M_店舗 "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & xstrLogonKigyoCd
		Case "2" 'ザー本部ログオン時
			xSql = xSql & "SELECT row_number()OVER (ORDER BY CASE WHEN M_店舗.企業CD = " & xstrLogonKigyoCd & " THEN 0 ELSE M_店舗.企業CD END, M_店舗.店舗CD) AS 表示順"
			xSql = xSql & "     , M_店舗.企業CD"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗区分"
			xSql = xSql & "     , M_店舗.店舗名称 AS 表示名称"
			xSql = xSql & "     , M_店舗.表示切替日"
			xSql = xSql & "     , M_店舗.更新日付"
			xSql = xSql & "  FROM (SELECT M_店舗.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_店舗.店舗名称"
			xSql = xSql & "             , M_店舗.店舗区分"
			xSql = xSql & "             , (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
			xSql = xSql & "                     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
			xSql = xSql & "                     ELSE '9999/99/99'"
			xSql = xSql & "                 END ) AS 表示切替日"
			xSql = xSql & "             , M_店舗.更新日付"
			xSql = xSql & "          FROM M_店舗"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_店舗詳細"
			xSql = xSql & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_企業修正"
			xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "         WHERE M_店舗.企業CD = " & xstrLogonKigyoCd
			xSql = xSql & "         UNION "
			xSql = xSql & "        SELECT M_店舗.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_店舗.店舗名称"
			xSql = xSql & "             , M_店舗.店舗区分"
			xSql = xSql & "             , (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
			xSql = xSql & "                     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
			xSql = xSql & "                     ELSE '9999/99/99'"
			xSql = xSql & "                 END ) AS 表示切替日"
			xSql = xSql & "             , M_店舗.更新日付"
			xSql = xSql & "          FROM M_店舗"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_店舗詳細"
			xSql = xSql & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_企業修正"
			xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "         WHERE FCｻﾞｰ企業CD   = " & xstrLogonKigyoCd
			xSql = xSql & "       ) M_店舗"
			xSql = xSql & " WHERE 1=1"
		Case "3" 'SVRログオン時
			xSql = xSql & "SELECT row_number()OVER (ORDER BY CASE WHEN M_店舗.企業CD = " & xstrLogonKigyoCd & " THEN 0 ELSE M_店舗.企業CD END, M_店舗.店舗CD) AS 表示順"
			xSql = xSql & "     , M_店舗.企業CD"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , M_店舗.店舗区分"
			xSql = xSql & "     , CASE WHEN M_企業.企業CD = " & xstrLogonKigyoCd
			xSql = xSql & "            THEN M_店舗.店舗名称"
			xSql = xSql & "            ELSE M_店舗.店舗名称 + '(' + M_企業.企業略称 + ')'"
			xSql = xSql & "        END AS 表示名称"
			xSql = xSql & "     , (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
			xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) AS 表示切替日"
			xSql = xSql & "     , M_店舗.更新日付"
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
			xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & xstrLogonKigyoCd
			xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End Select
	
	'生成SQLを返却
	cfGetTenpoSelectSqlSubQuery = xSql
	
End Function
%>


<%
Function cfGetLogonTenpoIndex()
'************************************************************************
'*  関数名		: Sub cfGetLogonTenpoIndex()
'*  版数		: 001
'*  機能概要	: 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数		: 無し
'*  戻り値		: ログオン店舗のインデックス
'*  備考		: 
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
'************************************************************************
	cfGetLogonTenpoIndex = agintFcTenpoSelect_LogonTenpoIndex
End Function
%>


<%
Sub csCreateKigyoListOptionHtml(xflgNoSelect, xlngSelectedCd)
'************************************************************************
'*  関数名		: Sub csCreateKigyoListOptionHtml()
'*  版数		: 001
'*  機能概要	: 企業一覧のリスト用のOPTIONのリストを出力する
'*  引数		: xflgNoSelect   : "選択無し"出力フラグ
'*				: xlngSelectedCd : 初期選択する企業CD
'*  戻り値		: 無し
'*  備考		: 
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	'"選択無し"を出力
	If xflgNoSelect = True Then
		%>
		<option value="0" <%If CStr(xlngSelectedCd) = "0" Then Response.Write("selected") End If%>>選択無し</option>
		<%
	End If
	
	'企業リストを順次出力
	For xIdx = 0 To UBound(agarrFcTenpoSelect_KigyoSelectList, 2)
		%>
		<option value="<%= agarrFcTenpoSelect_KigyoSelectList(2, xIdx)%>" <%If CStr(xlngSelectedCd) = agarrFcTenpoSelect_KigyoSelectList(0, xIdx) Then Response.Write("selected") End If%>><%= agarrFcTenpoSelect_KigyoSelectList(1, xIdx)%></option>
		<%
	Next
	
End Sub
%>


<%
Sub csCreateTenpoMultiSearchIncludeHtml()
'************************************************************************
'*  関数名		: Sub csCreateTenpoMultiSearchIncludeHtml()
'*  版数		: 001
'*  機能概要	: 店舗マルチ選択の検索画面のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: 2011/05/09 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<%'固有Javascript%>
<script type="text/javascript" src="../../common_t/fcTenpoSelect/fcTenpoSelect.js?Rev12.1.13"></script>
<script type="text/javascript">
<!--
function cfFcTenpoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoListSearch.txtCodeFrom","document.frmTenpoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoListSearch.txtName" %>
	// 正常終了
	return true;
}

agFcTenpoSelect_Mode = '<%= agintFcTenpoSelect_Mode%>';
agFcTenpoSelect_LogonKigyoCd = '<%= agstrFcTenpoSelect_LogonKigyoCd%>';
agFcTenpoSelect_LogonUserId = '<%= agstrFcTenpoSelect_LogonUserId%>';
agFcTenpoSelect_KitenDay = '<%= agstrFcTenpoSelect_KitenDay%>';
agFcTenpoSelect_TenpoKbn = '<%= agintFcTenpoSelect_TenpoKbn%>';

//-->
</script>
<%
End Sub
%>

<%
Sub csCreateTenpoMultiSearchForPortalIncludeHtml()
'************************************************************************
'*  関数名		: Sub csCreateTenpoMultiSearchForPortalIncludeHtml()
'*  版数		: 001
'*  機能概要	: ポータル画面向けの店舗マルチ選択の検索画面のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: 2011/05/09 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<%'固有Javascript%>
<script type="text/javascript" src="../../common_t/fcTenpoSelect/fcTenpoSelectForPortal.js"></script>
<script type="text/javascript">
<!--
function cfFcTenpoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoListSearch.txtCodeFrom","document.frmTenpoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoListSearch.txtName" %>
	// 正常終了
	return true;
}

agFcTenpoSelect_Mode = '<%= agintFcTenpoSelect_Mode%>';
agFcTenpoSelect_LogonKigyoCd = '<%= agstrFcTenpoSelect_LogonKigyoCd%>';
agFcTenpoSelect_LogonUserId = '<%= agstrFcTenpoSelect_LogonUserId%>';
agFcTenpoSelect_KitenDay = '<%= agstrFcTenpoSelect_KitenDay%>';
agFcTenpoSelect_TenpoKbn = '<%= agintFcTenpoSelect_TenpoKbn%>';

//-->
</script>
<%
End Sub
%>


<%
Sub csCreateTenpoMultiSearchHtml(xTopPosition, xLeftPosition)
'************************************************************************
'*  関数名		: Sub csCreateTenpoMultiSearchHtml()
'*  版数		: 001
'*  機能概要	: 店舗マルチ選択の検索画面のHTMLを作成
'*  引数		: xTopPosition  : 上位置(px)
'*				: xLeftPosition : 左位置(px)
'*  備考		: 
'*  更新履歴	: 2011/05/09 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<div id="idTenpoSearchArea" class="PopupWrapper common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">店舗選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
		
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmTenpoListSearch">
			<table class="TenpoSearchArea_SearchTable" style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td width="*" class="common_search_cell_field">
					<select size="1" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" name="txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" style="width:200px;">＊
				</td>
			</tr>
			</table>
			<div style="clear:both;">
			</div>
		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idTenpoSearchArea_MeisaiWrapper" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idTenpoSearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" onclick="document.frmTenpoListSearch.reset();">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" onclick="if(cfFcTenpoSelectInputCheck() == true){cfExecuteTenpoSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</div>

<%
End Sub
%>


<%
Sub csCreateTenpoMultiSearchHtml_NoFrame()
'************************************************************************
'*  関数名		: Sub csCreateTenpoMultiSearchHtml_NoFrame()
'*  版数		: 001
'*  機能概要	: 店舗マルチ選択の検索画面のHTMLを作成(フレーム無し)
'*  引数		: xTopPosition : 縦位置
'*  備考		: 
'*  更新履歴	: 2011/05/09 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<div id="idTenpoSearchArea" class="PopupWrapper common_search_background">
	
	<%'タイトル部%>
	<div class="common_search_div_title" style="width:94%; margin-left:3%; margin-right:3%;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">店舗選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%;">
		<form name="frmTenpoListSearch">
			<table class="TenpoSearchArea_SearchTable" style="width:100%;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td width="60px" class="common_search_cell_header">
					表示件数
				</td>
				<td width="*" class="common_search_cell_field">
					<select size="1" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" name="txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					<table style="width:100%">
					<tr>
						<td>＊</td>
						<td><input type="text" name="txtName" class="txt_100per"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
				
		<%'Ajax待ち画像%>
		<table id="idAjaxWaitGif" style="position:absolute; top:90px; left:0px; width:100%; display:none;">
		<tr>
			<td class="cell_center">
				<table align="center" class="tbl_radius" style="background-color:white;">
				<tr>
					<td><img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>"></td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	
	<%'明細部%>
	<div id="idTenpoSearchArea_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%;">
	</div>
	
	<%'コマンドボタン部%>
	<div id="idTenpoSearchArea_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" onclick="document.frmTenpoListSearch.reset();">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" onclick="if(cfFcTenpoSelectInputCheck() == true){cfExecuteTenpoSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</table>

<%
End Sub

Function cfGetGyotaiList(vStrMode, vStrSelKigyoCd, vStrLogonKigyoCd, vStrLogonId, vStrKitenDay,ByRef rTempCnt,ByRef rTempTbl())
'************************************************************************
'*  関数名		: Sub cfGetGyotaiList()
'*  版数	  	: 001
'*  機能概要	: 業態セレクト用データ取得
'*  引数		  : vStrMode	        : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				    : vStrSelKigyoCd    : 選択した企業CD
'*				    : vStrLogonKigyoCd  : ログオン企業CD
'*				    : vStrLogonId       : ログオンユーザID
'*				    : vStrKitenDay      : 基点日
'*  戻り値		: rTempCnt          : 取得データ件数
'*				    : rTempTbl()        : 取得データ配列
'*  備考		  : 
'*  更新履歴	: Rev 11.6.17 新規作成 by 橋本
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrSelKigyoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	
	'--------------------------------------------------------
	' 業態リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_業態.企業CD"
	xSql = xSql & "     , M_業態.業態CD"
	xSql = xSql & "     , M_業態.業態名称"
	xSql = xSql & "  FROM M_業態"
	xSql = xSql & " INNER JOIN M_店舗 " 
	xSql = xSql & " ON M_店舗.企業CD = M_業態.企業CD AND M_店舗.業態CD = M_業態.業態CD "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 表示企業CD, 表示店舗CD"
	xSql = xSql & "             , MIN(表示順) AS 表示順"
	Select Case vStrMode
		Case "0"
			xSql = xSql & "          FROM MT_店舗選択表示"
		Case "1"
			xSql = xSql & "          FROM MT_店舗選択表示_See"
		Case "2"
			xSql = xSql & "          FROM MT_店舗選択表示_Sor"
		Case "3"
			xSql = xSql & "          FROM MT_店舗選択表示_Svr"
	End Select
	xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & vStrLogonKigyoCd
	If vStrMode = "3" Then
		xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & vStrLogonId & "'"
	End If
	xSql = xSql & "           AND 表示切替日 >= '" & vStrKitenDay & "'"
	If vStrSelKigyoCd <> "0" Then
		xSql = xSql & "           AND 表示企業CD = " & vStrSelKigyoCd
	End If
	xSql =xSql & "         GROUP BY"
	xSql =xSql & "               表示企業CD,表示店舗CD"
	xSql =xSql & "       ) WK_企業"
	xSql =xSql & "    ON  M_店舗.企業CD = WK_企業.表示企業CD "
	xSql =xSql & "    AND M_店舗.店舗CD = WK_企業.表示店舗CD "
	xSql =xSql & "    GROUP BY M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 "
	xSql =xSql & " ORDER BY"
	xSql =xSql & "       min(WK_企業.表示順)"
	xSql =xSql & "     , M_業態.企業CD"
	xSql =xSql & "     , M_業態.業態CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, rTempCnt, rTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfGetGyotaiList(fcTenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")	
			cfGetGyotaiList = False
		Case SQL_DATA_NONE
		  cfGetGyotaiList = False
		Case SQL_SUCCESS
		  cfGetGyotaiList = True
	End Select
End Function
%>
