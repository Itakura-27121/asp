<!-- Rev 18.8.21 common.asp -->

<%
Function cfCheckSelectBoxMaster(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfCheckSelectBoxMaster() 
'*  機能概要	: 表示店舗一覧のマスタテーブルをチェックし、必要な場合はデータ登録を行う。
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xDbConnectFlag   : DB接続ﾌﾗｸﾞ
'*  戻り値		: SQL_SUCCESS:処理成功、SQL_DATA_NONE:データ無し、SQL_NG:DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTableName
	Dim xblnFlgMstExsist
	Dim xblnFlgMstUpdated
	Dim xTempTbl()
	Dim xTempCnt
	
	cfCheckSelectBoxMaster = False
	
	'変数初期化
	xblnFlgMstExsist                = False
	xblnFlgMstUpdated               = False
	xTableName                      = cfGetTargetMasterTableName(xintMode)
	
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
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfCheckSelectBoxMaster(common.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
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
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "cfCheckSelectBoxMaster(common.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
				Exit Function
			Case SQL_SUCCESS
				xblnFlgMstUpdated = True
		End Select
	End If
	
	'---------------------------------------------
	' 表示店舗マスタ登録処理実行
	'---------------------------------------------
	If (xblnFlgMstExsist = False) Or (xblnFlgMstUpdated = True) Then
		
		'DB接続
		If xDbConnectFlag = True Then
			If cfConnectDatabase = False Then
				Exit Function
			End If
		End If
		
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
			Call csOutputLogTxt(err.number, "cfCheckSelectBoxMaster(common.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			If xDbConnectFlag = True Then
				Call cfCloseDatabase
			End If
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
			Call csOutputLogTxt(err.number, "cfCheckSelectBoxMaster(common.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			If xDbConnectFlag = True Then
				Call cfCloseDatabase
			End If
			Exit Function
		End If
		
		'DB接続解除		
		If xDbConnectFlag = True Then
			Call cfCloseDatabase
		End If
		
	End If
	
	'正常終了
	cfCheckSelectBoxMaster = True
	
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
'*				: Rev 11.9.8 更新日付はM_企業も見るように修正 by 神田
'*				: Rev 13.1.10 FCジー・ザーログイン時、条件に「真FC区分=1」を追加 by 神田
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
''			xSql = xSql & "     , M_店舗.更新日付"
			xSql = xSql & "     , CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
			xSql = xSql & "  FROM M_店舗  "
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_店舗詳細 "
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD "
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_企業修正 "
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD "
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_企業 "
			xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD "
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
''			xSql = xSql & "     , M_店舗.更新日付"
			xSql = xSql & "     , CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
			xSql = xSql & "  FROM M_店舗 "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD"
			xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & xstrLogonKigyoCd
			xSql = xSql & "   AND M_店舗.真FC区分 = 1 "		'←念のため、真FC区分も条件に追加 Rev 13.1.10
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
''			xSql = xSql & "             , M_店舗.更新日付"
			xSql = xSql & "             , CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
			xSql = xSql & "          FROM M_店舗"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_店舗詳細"
			xSql = xSql & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_企業修正"
			xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_企業"
			xSql = xSql & "            ON M_店舗.企業CD = M_企業.企業CD"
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
''			xSql = xSql & "             , M_店舗.更新日付"
			xSql = xSql & "             , CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
			xSql = xSql & "          FROM M_店舗"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_店舗詳細"
			xSql = xSql & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_企業修正"
			xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_企業"
			xSql = xSql & "            ON M_店舗.企業CD = M_企業.企業CD"
			xSql = xSql & "         WHERE FCｻﾞｰ企業CD   = " & xstrLogonKigyoCd
			xSql = xSql & "           AND M_店舗.真FC区分 = 1 "		'←念のため、真FC区分も条件に追加 Rev 13.1.10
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
''			xSql = xSql & "     , M_店舗.更新日付"
			xSql = xSql & "     , CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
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
Function cfGetTargetMasterTableName(xintMode)
'************************************************************************
'*  関数名		: Function cfGetTargetMasterTableName() 
'*  機能概要	: 表示店舗一覧を保持するテーブル名称を取得する
'*  引数		: xintMode : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*  戻り値		: テーブル名文字列
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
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
Function cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xstrSelectedKigyoCd, xstrSelectedTenpoIndex)
'************************************************************************
'*  関数名		: Function cfGetSelectedTenpoSubQuery()
'*  機能概要	: 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数		: xintMode	             : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd       : ログオン企業CD
'*				: xstrLogonUserId        : ログオンユーザID
'*      　　　	: xintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay           : 基点日
'*      　　　	: xstrSelectedKigyoCd    : 選択企業CD
'*      　　　	: xstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
	Dim xSql
	
	xSql = xSql & "SELECT 表示企業CD AS 企業CD"
	xSql = xSql & "     , 表示店舗CD AS 店舗CD"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(xintMode)
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If CStr(xintMode) = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	Select Case CStr(xintTenpoKbn)
		Case "0" '店舗
			xSql = xSql & "   AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND 表示店舗区分 = 2"
	End Select
	If CStr(xstrSelectedKigyoCd) <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & xstrSelectedKigyoCd
	End If
	If InStr("," & Trim(CStr(xstrSelectedTenpoIndex)) & ",", ",0,") = 0 Then
		xSql = xSql & "   AND 表示順 IN (" & xstrSelectedTenpoIndex & ")"
	End If
	If CStr(xstrKitenDay) <> "" Then
		xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	End If
	
	'生成SQLを返却
	cfGetSelectedTenpoSubQuery = xSql
	
End Function
%>

<%
Function cfJudgeHeitenTenpo(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xDbConnectFlag)
'************************************************************************
'*  関数名　　　: Function cfJudgeHeitenTenpo()
'*  機能概要　　: 閉店店舗かどうか判断
'*  引数　　　　: xintMode	             : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*  　　　　　　: xstrLogonKigyoCd       : ログオン企業CD
'*  　　　　　　: xstrLogonUserId        : ログオンユーザID
'*  　　　　　　: xintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*  　　　　　　: xstrKitenDay           : 基点日
'*  　　　　　　: xstrSelectedKigyoCd    : 選択企業CD
'*  　　　　　　: xstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)
'*  　　　　　　: xDbConnectFlag         : DB接続ﾌﾗｸﾞ
'*  戻り値　　　: SQL_SUCCESS   : 閉店店舗でない
'*  　　　　　　: SQL_DATA_NONE : 閉店店舗
'*  　　　　　　: SQL_NG        : DBｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.9 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xReturnValue

	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xstrSelectedKigyoCd, xstrSelectedTenpoIndex)
	xSql = xSql & "       ) WK_選択店舗"
	xReturnValue = cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
	Select Case xReturnValue
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfJudgeHeitenTenpo(common.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
	End Select

	cfJudgeHeitenTenpo = xReturnValue

End Function
%>

<%
Function cfSessionCheck_t_Select()
'************************************************************************
'*  関数名		: Function cfSessionCheck_t_Select()
'*  機能概要	: 新システム向けセッションチェック(SelectBox用)
'*  引数		: 無し
'*  戻り値		: True:チェックOK、False:チェックNG
'*  備考		: 
'*  更新履歴	: Rev 11.9.9 新規作成 by 神田
'*  			: Rev 12.1.16 csSessionSetLogonDevice → csSessionSetLogonDevice_t by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    
    cfSessionCheck_t_Select = cfSessionChk()
    
End Function
%>

<%
Function cfGetNoSelectLabelName(ByVal vintNoSelectLabelType)
'************************************************************************
'*  関数名      : Function cfGetNoSelectLabelName() 
'*  機能概要    : 選択なし項目のラベル名称を取得する
'*  引数        : ByVal vintNoSelectLabelType : 選択なし項目のラベル区分(IN)
'*  戻り値      : 選択なし項目のラベル名称
'*  備考        : selectbox_param\common.asp から cfGetNoSelectLabelName をコピーして作成
'*  更新履歴    : Rev 18.8.21  新規作成 by 川村
'************************************************************************
	Select Case CInt(vintNoSelectLabelType)
	Case G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI
		cfGetNoSelectLabelName  = "指定無し"
	Case G_CON_NOSELECT_LABEL_TYPE_KIHONHAISOU
		cfGetNoSelectLabelName  = "基本配送"
	Case G_CON_NOSELECT_LABEL_TYPE_ALL_KIGYO
		cfGetNoSelectLabelName  = "全企業"
	Case G_CON_NOSELECT_LABEL_TYPE_ALL_EIGYOSHO
		cfGetNoSelectLabelName  = "全営業所"
	Case G_CON_NOSELECT_LABEL_TYPE_BLANK
		cfGetNoSelectLabelName  = "　"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI
		cfGetNoSelectLabelName  = "全ての業態"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO
		cfGetNoSelectLabelName  = "全ての店舗"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU
		cfGetNoSelectLabelName  = "全ての地区"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI
		cfGetNoSelectLabelName  = "全ての大分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI
		cfGetNoSelectLabelName  = "全ての中分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI
		cfGetNoSelectLabelName  = "全ての仕入先"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_EIGYOSHO
		cfGetNoSelectLabelName  = "全ての営業所"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO
        cfGetNoSelectLabelName  = "全ての企業"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_ORDERBOOK
        cfGetNoSelectLabelName  = "全てのオーダーブック"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON
        cfGetNoSelectLabelName  = "全ての部門"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_GROUP
        cfGetNoSelectLabelName  = "全てのメニューグループ"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUMON
        cfGetNoSelectLabelName  = "全てのメニュー部門"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI
        cfGetNoSelectLabelName  = "全てのメニュー分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_SHOKUZAIBUNRUI
        cfGetNoSelectLabelName  = "全ての食材大分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_TIME_ZONE
        cfGetNoSelectLabelName  = "全ての時間帯"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_KAMOKU
        cfGetNoSelectLabelName  = "全ての科目"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN
        cfGetNoSelectLabelName  = "全ての配送パターン"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI
        cfGetNoSelectLabelName  = "全ての発注分類"
    Case Else
		cfGetNoSelectLabelName  = "選択無し"
	End Select
End Function
%>