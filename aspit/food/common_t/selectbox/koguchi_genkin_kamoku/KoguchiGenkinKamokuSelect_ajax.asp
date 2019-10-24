<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../include.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: KoguchiGenkinKamokuSelect_ajax.asp
'*	機能概要		: 小口現金科目セレクトボックスの中身を変更する
'*	備考			: 
'*	更新履歴		: Rev 12.12.19 No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************

	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:小口現金科目CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xstrblankValue
	Dim xstrblankText

	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = Trim(CStr(Request("hidInitSelected")))
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	
	'--------------------------------------------------------
	' 表示小口現金科目リスト取得
	'--------------------------------------------------------
	xSql = "SELECT"
	xSql = xSql & " [科目CD]"
	xSql = xSql & ",CAST([科目CD] AS VARCHAR) + ':' + [科目名称]"
	xSql = xSql & " FROM [M_小口現金科目]"
	'WHERE句
	xSql = xSql & " WHERE EXISTS ("
	xSql = xSql & " SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId, xstrTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & ") TMP_店舗"
	xSql = xSql & " WHERE TMP_店舗.企業CD = [M_小口現金科目].[企業CD]"
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & " AND TMP_店舗.企業CD = " & xstrSelKigyoCd
	End If
	xSql = xSql & ")"
	xSql = xSql & " AND [小口区分] = 1"
	xSql = xSql & " GROUP BY [科目CD],[科目名称]"
	xSql = xSql & " ORDER BY [科目CD],[科目名称]"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(KoguchiGenkinKamokuSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	If xstrFlgNoSelect = "1" Then
		xstrblankValue = "0"
		xstrblankText  = "選択無し"
	Else
		xstrblankValue = Null
		xstrblankText  = Null
	End If
	If IsNull(xstrInitSelected) Or xstrInitSelected = "" Then
		If xstrFlgNoSelect = "1" Then
			xstrInitSelected = xstrblankValue
		Else
			If xTempCnt > 0 Then
				xstrInitSelected = xTempTbl(0, 0)
			End If
		End If
	End If
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Call csMakeTblList3(xTempTbl, xTempCnt, 0, 1, xstrInitSelected, xstrblankValue, xstrblankText)
%>
