<!-- vbscript.asp -->
<%
'************************************************************************
'*  モジュール名	: vbscript.asp
'*  版数			: 001
'*  機能概要		: 検索処理
'*  備考			:
'*  更新履歴		: 2012/10/22 新規作成 by tamura
'************************************************************************
	Dim apSearchTenpo_KigyoCode
	Dim apSearchTenpo_CodeFrom
	Dim apSearchTenpo_CodeTo
	Dim apSearchTenpo_Name
	Dim apSearchTenpo_DispMaxCnt
	Dim apSearchTenpo_KensakuHoukou
	Dim apSearchTenpo_StartNum
	Dim apSearchTenpo_TenpoTbl()
	Dim apSearchTenpo_TenpoCnt
	Dim apSearchTenpo_TenpoKubun
%>	

<%
Function afSearchTenpo_GetTenpoList()
'************************************************************************
'*  関数名		: Function afSearchTenpo_GetTenpoList()
'*  版数		: 001
'*  機能概要	: 店舗のリストを取得
'*  引数		: 
'*  戻り値		: SQL_DATA_NONE : 検索結果なし
'*				: SQL_DATA_DEL  : 他ユーザによる削除
'*				: SQL_NG        : SQLエラー
'*				: その他        : 取得成功
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim objBASP
	Dim xResult
	Dim xKijunbi
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apSearchTenpo_KigyoCode     = CLng(Trim(CStr(Request("KigyoCode"))))
	apSearchTenpo_CodeFrom      = Trim(CStr(Request("CodeFrom")))
	If apSearchTenpo_CodeFrom = "" Then
		apSearchTenpo_CodeFrom = "0"
	End If
	apSearchTenpo_CodeTo = Trim(CStr(Request("CodeTo")))
	If apSearchTenpo_CodeTo = "" Then
		apSearchTenpo_CodeTo = "9999"
	End If
	apSearchTenpo_Name          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	apSearchTenpo_DispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	apSearchTenpo_KensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	apSearchTenpo_StartNum      = CInt(Trim(CStr(Request("StartNum"))))
	
	If CStr(Trim(CStr(Request("Kijunbi")))) = "" Then
		xKijunbi = Format(now, "yyyy/mm/dd")
	Else
		xKijunbi = CStr(Trim(CStr(Request("Kijunbi"))))
	End if
	
	apSearchTenpo_TenpoKubun = CStr(Trim(Request("TenpoKubun")))

	Set objBASP = Nothing
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD"
	xSql = xSql & "     , 表示名称"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "  FROM MT_店舗選択表示"

	xSql = xSql & "  LEFT JOIN M_店舗"
	xSql = xSql & "    ON MT_店舗選択表示.表示企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND MT_店舗選択表示.表示店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & apSearchTenpo_KigyoCode
	xSql = xSql & "   AND 表示切替日 >= '" & xKijunbi & "'"
	xSql = xSql & "   AND M_店舗.店舗CD >= " & apSearchTenpo_CodeFrom
	xSql = xSql & "   AND M_店舗.店舗CD <= " & apSearchTenpo_CodeTo
	If apSearchTenpo_Name <> "" Then
		xSql = xSql & "   AND M_店舗.店舗名称 LIKE '%" & apSearchTenpo_Name & "%'"
	End If
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99'"
	xSql = xSql & "         END ) >= '" & xKijunbi & "'"

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"

	'SQL実行
	xResult = cfMkSearchTbl(xSql, apSearchTenpo_KensakuHoukou, apSearchTenpo_DispMaxCnt, apSearchTenpo_StartNum, apSearchTenpo_TenpoCnt, apSearchTenpo_TenpoTbl, True)
	
	'結果返却
	afSearchTenpo_GetTenpoList = xResult
	
End Function
%>
