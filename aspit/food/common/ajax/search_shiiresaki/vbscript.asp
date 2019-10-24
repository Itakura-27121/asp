<!--vbscript.asp-->
<%
'************************************************************************
'*  モジュール名	: vbscript.asp
'*  版数			: 001
'*  機能概要		: 検索処理
'*  備考			:
'*  更新履歴		: 2011/03/17 Ver 001 新規作成 by 鈴木
'*					: 2011/04/09 Rev 11.4.9 GSF050対応 by 吉村
'*  　　　　　　　　: Rev 11.10.28 ｻﾞｰ対応(GSF042)を追加 by 神田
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
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'*				: 2011/04/09 Rev 11.4.9 GSF050対応 by 吉村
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
	
	Set objBASP = Nothing
	
	'抽出SQL作成
	xSql = ""
	Select Case Session("PROCID")
		Case "GSF050"
			'TenpoCodeの値が"STR(M_店舗.FC区分,1)+STR(M_店舗.店舗区分,1)+REPLACE(STR(M_店舗.業態CD,4),' ',0)+REPLACE(STR(M_店舗.店舗CD,4),' ',0)"
			apSearchShiiresaki_TenpoCode = Right(apSearchShiiresaki_TenpoCode, 4)
			'selectbox valueの値が"STR(M_企業仕入先.合計端数桁数,1) + STR(M_企業仕入先.合計端数処理区分,1) + STR(M_企業仕入先.消費税端数桁数,1) + STR(M_企業仕入先.消費税端数処理区分,1) + REPLACE(STR(TMP_仕入先選択.仕入先CD,8),' ',0)"
			
			'SELECT
			xSql = xSql & "SELECT TMP_店舗仕入先.仕入先CD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , STR(M_企業仕入先.合計端数桁数,1) + STR(M_企業仕入先.合計端数処理区分,1)"
			xSql = xSql & "      + STR(M_企業仕入先.消費税端数桁数,1) + STR(M_企業仕入先.消費税端数処理区分,1) + REPLACE(STR(TMP_店舗仕入先.仕入先CD,8),' ',0) コード"
			'FROM
			xSql = xSql & " FROM (SELECT * FROM M_店舗仕入先選択"
			xSql = xSql &       " WHERE 企業CD=" & apSearchShiiresaki_KigyoCode
			xSql = xSql &         " AND REPLACE(STR(店舗CD,4),' ',0) = " & apSearchShiiresaki_TenpoCode
			xSql = xSql &         " AND 自動検品区分<>1" 
			xSql = xSql &     " AND 仕入先CD >= " & apSearchShiiresaki_CodeFrom 
			xSql = xSql &     " AND 仕入先CD <= " & apSearchShiiresaki_CodeTo
			xSql = xSql & ") TMP_店舗仕入先"
			'JOIN
			xSql = xSql & " LEFT JOIN M_企業仕入先"  
			xSql = xSql &   " ON TMP_店舗仕入先.仕入先CD = M_企業仕入先.仕入先CD"
			xSql = xSql &  " AND TMP_店舗仕入先.企業CD = M_企業仕入先.企業CD"
			if apSearchShiiresaki_Name <> "" then
				xSql = xSql & " WHERE M_企業仕入先.仕入先略称 like '%" & apSearchShiiresaki_Name & "%'"
			end if
			xSql = xSql & " ORDER BY TMP_店舗仕入先.優先順位,TMP_店舗仕入先.仕入先CD" 

		Case "GSF042"
			xSql = xSql & "SELECT M_店舗仕入先選択.仕入先CD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
			xSql = xSql & "  FROM M_店舗仕入先選択"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_企業仕入先"
			xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
			If apSearchShiiresaki_KigyoCode = 0 Then
				'企業CD = 0 は自企業
				xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & Clng(Session("wk_ComCD"))
			Else
				xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & apSearchShiiresaki_KigyoCode
			End If
			If apSearchShiiresaki_TenpoCode = "0" Or apSearchShiiresaki_TenpoCode = "" Then
				'店舗CD = 「選択無し」の場合、全店舗の仕入先を表示させる
				xSql = xSql & "	  AND M_店舗仕入先選択.店舗CD IN (" & apSearchShiiresaki_AllTenpoCode & ")"
			Else
				xSql = xSql & "	  AND M_店舗仕入先選択.店舗CD = " & apSearchShiiresaki_TenpoCode
			End If
			xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD >= " & apSearchShiiresaki_CodeFrom
			xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD <= " & apSearchShiiresaki_CodeTo
			If apSearchShiiresaki_Name <> "" Then
				xSql = xSql & "   AND M_企業仕入先.仕入先略称 Like '%" & apSearchShiiresaki_Name & "%'"
			End If
			xSql = xSql & " GROUP BY"
			xSql = xSql & "       M_店舗仕入先選択.優先順位"
			xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       M_店舗仕入先選択.優先順位"
			xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"

		Case Else
			If apSearchShiiresaki_TenpoCode = "" _
					Or apSearchShiiresaki_TenpoCode = "0" _
					Or apSearchShiiresaki_TenpoCode = "null" _
					Or apSearchShiiresaki_TenpoCode = "NOSELECT" Then
				xSql = xSql & "SELECT 仕入先CD"
				xSql = xSql & "     , 仕入先略称"
				xSql = xSql & "     , 仕入先CD"
				xSql = xSql & "  FROM M_企業仕入先"
				xSql = xSql & " WHERE 企業CD =  " & apSearchShiiresaki_KigyoCode
				xSql = xSql & "   AND 仕入先CD >= " & apSearchShiiresaki_CodeFrom
				xSql = xSql & "   AND 仕入先CD <= " & apSearchShiiresaki_CodeTo
				If apSearchShiiresaki_Name <> "" Then
					xSql = xSql & "   AND 仕入先略称 Like '%" & apSearchShiiresaki_Name & "%'"
				End If
				xSql = xSql & " ORDER BY"
				xSql = xSql & "       M_企業仕入先.仕入先CD"
			Else
				xSql = xSql & "SELECT M_店舗仕入先選択.仕入先CD"
				xSql = xSql & "     , M_企業仕入先.仕入先略称"
				xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
				xSql = xSql & "  FROM M_店舗仕入先選択"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       M_企業仕入先"
				xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
				xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & apSearchShiiresaki_KigyoCode
				xSql = xSql & "	  AND M_店舗仕入先選択.店舗CD = " & apSearchShiiresaki_TenpoCode		
				xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD >= " & apSearchShiiresaki_CodeFrom
				xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD <= " & apSearchShiiresaki_CodeTo
				If apSearchShiiresaki_Name <> "" Then
					xSql = xSql & "   AND M_企業仕入先.仕入先略称 Like '%" & apSearchShiiresaki_Name & "%'"
				End If
				xSql = xSql & " ORDER BY"
				xSql = xSql & "       M_店舗仕入先選択.優先順位"
				xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
			End If
	End Select
	'SQL実行
	xResult = cfMkSearchTbl(xSql, apSearchShiiresaki_KensakuHoukou, apSearchShiiresaki_DispMaxCnt, apSearchShiiresaki_StartNum, apSearchShiiresaki_ShiiresakiCnt, apSearchShiiresaki_ShiresakiTbl, True)
	'結果返却
	afSearchShiiresaki_GetShiiresakiList = xResult
	
End Function
%>
