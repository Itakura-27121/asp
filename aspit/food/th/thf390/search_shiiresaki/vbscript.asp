<!--vbscript.asp-->
<%
'************************************************************************
'*  モジュール名	: vbscript.asp
'*  版数			: 001
'*  機能概要		: 検索処理
'*  備考			:
'*  更新履歴	    : 2012/10/22 新規作成 by tamura
'************************************************************************
	Dim apSearchShiiresaki_KigyoCode
	Dim apSearchShiiresaki_TenpoCode
	Dim apSearchShiiresaki_CodeFrom
	Dim apSearchShiiresaki_CodeTo
	Dim apSearchShiiresaki_Name
	Dim apSearchShiiresaki_DispMaxCnt
	Dim apSearchShiiresaki_KensakuHoukou
	Dim apSearchShiiresaki_StartNum
	Dim apSearchShiiresaki_ShiresakiTbl()
	Dim apSearchShiiresaki_ShiiresakiCnt
	Dim apSearchShiiresaki_AllTenpoCode
	Dim apSearchShiiresaki_Kijunbi
%>	

<%
Function afSearchShiiresaki_GetShiiresakiList()
'************************************************************************
'*  関数名		: Function afSearchShiiresaki_GetShiiresakiList()
'*  版数		: 001
'*  機能概要	: 店舗のリストを取得
'*  引数		: 
'*  戻り値		: SQL_DATA_NONE : 検索結果なし
'*				: SQL_DATA_DEL  : 他ユーザによる削除
'*				: SQL_NG        : SQLエラー
'*				: その他        : 取得成功
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************
	Dim xSql
	Dim objBASP
	Dim xResult
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apSearchShiiresaki_KigyoCode     = CLng(Trim(CStr(Request("KigyoCode"))))
	apSearchShiiresaki_TenpoCode     = Trim(CStr(Request("TenpoCode")))
	apSearchShiiresaki_AllTenpoCode  = Trim(CStr(Request("AllTenpoCode")))
	apSearchShiiresaki_CodeFrom      = Trim(CStr(Request("CodeFrom")))
	If apSearchShiiresaki_CodeFrom = "" Then
		apSearchShiiresaki_CodeFrom = "0"
	End If
	apSearchShiiresaki_CodeTo = Trim(CStr(Request("CodeTo")))
	If apSearchShiiresaki_CodeTo = "" Then
		apSearchShiiresaki_CodeTo = "99999999"
	End If
	apSearchShiiresaki_Name          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	apSearchShiiresaki_DispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	apSearchShiiresaki_KensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	apSearchShiiresaki_StartNum      = CInt(Trim(CStr(Request("StartNum"))))
	If CStr(Trim(CStr(Request("Kijunbi")))) = "" Then
		apSearchShiiresaki_Kijunbi = Format(now, "yyyy/mm/dd")
	Else
		apSearchShiiresaki_Kijunbi = CStr(Trim(CStr(Request("Kijunbi"))))
	End if
	
	Set objBASP = Nothing
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先CD"
	xSql = xSql & "     , MIN(M_企業仕入先.仕入先略称)"
	xSql = xSql & "     , RIGHT('00000000' + M_企業仕入先.仕入先CD,9)"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & "	INNER JOIN"
	xSql = xSql & " M_店舗仕入先選択"
	xSql = xSql & "	ON"
	xSql = xSql & "		M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "	AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "	AND M_店舗仕入先選択.取引終了日 >= '" & format(cfSetDatetime(),"yyyy/mm/dd") & "'"
	xSql = xSql & " WHERE"
	xSql = xSql & "			M_企業仕入先.企業CD = " & apSearchShiiresaki_KigyoCode
	If apSearchShiiresaki_TenpoCode <> "0" Then
		xSql = xSql & "	AND M_店舗仕入先選択.店舗CD = "
		xSql = xSql & "		("
		xSql = xSql & "			SELECT 表示店舗CD"
		xSql = xSql & "			FROM MT_店舗選択表示"
		xSql = xSql & "			WHERE ﾛｸﾞｵﾝ企業CD = " & apSearchShiiresaki_KigyoCode
		xSql = xSql & "				AND 表示切替日 >= '" & apSearchShiiresaki_Kijunbi & "'"
		xSql = xSql & "				AND 表示順 = " & apSearchShiiresaki_TenpoCode
		xSql = xSql & "		)"
	End If
	xSql = xSql & "   AND M_企業仕入先.仕入先CD >= " & apSearchShiiresaki_CodeFrom
	xSql = xSql & "   AND M_企業仕入先.仕入先CD <= " & apSearchShiiresaki_CodeTo
	If apSearchShiiresaki_Name <> "" Then
		xSql = xSql & "   AND M_企業仕入先.仕入先略称 Like '%" & apSearchShiiresaki_Name & "%'"
	End If

	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	
	
	'SQL実行
	xResult = cfMkSearchTbl(xSql, apSearchShiiresaki_KensakuHoukou, apSearchShiiresaki_DispMaxCnt, apSearchShiiresaki_StartNum, apSearchShiiresaki_ShiiresakiCnt, apSearchShiiresaki_ShiresakiTbl, True)
	'結果返却
	afSearchShiiresaki_GetShiiresakiList = xResult
	
End Function
%>
