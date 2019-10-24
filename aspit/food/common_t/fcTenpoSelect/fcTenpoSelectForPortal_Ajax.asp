<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: fcTenpoSelect_Ajax.asp
'*  版数		: 001
'*  機能概要	: 店舗セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: 2011/05/24 Ver 001 版数を001とする by 鈴木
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
	Dim xstrTenpoIndexCsv

	'引継値取得
	xstrMode          = Trim(CStr(Request("hidMode")))
	xstrSelKigyoCd    = Trim(CStr(Request("hidSelKigyoCd")))
	xstrLogonKigyoCd  = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId       = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay      = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn      = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected  = Trim(CStr(Request("hidInitSelected")))
	xstrTenpoIndexCsv = Trim(CStr(Request("hidTenpoIndexCsv")))
	
	
	
	'表示店舗リスト取得
	xSql = ""
	xSql = xSql & "SELECT 表示企業CD"
	xSql = xSql & "     , 表示店舗CD"
	xSql = xSql & "     , 表示名称"
	xSql = xSql & "     , 表示順"
	Select Case xstrMode
		Case "0"
			xSql = xSql & "  FROM MT_店舗選択表示"
		Case "1"
			xSql = xSql & "  FROM MT_店舗選択表示_See"
		Case "2"
			xSql = xSql & "  FROM MT_店舗選択表示_Sor"
		Case "3"
			xSql = xSql & "  FROM MT_店舗選択表示_Svr"
	End Select
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xstrMode = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
	End If
	xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & xstrSelKigyoCd
	End If
	If xstrTenpoIndexCsv <> "" Then
		xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
	End If
	Select Case xstrTenpoKbn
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
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(fcTenpoSelect_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")	
			Response.End()
		Case SQL_DATA_NONE
			Response.End()
	End Select
	
	'HTML作成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<%If CInt(xTempCnt) >= 2 Then%>
<option value="0" selected><%= xTempTbl(2, 0)%>　他<%= CInt(xTempCnt)-1%>店舗</option>
<%End If%>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<option value="<%= xTempTbl(3, xIdx)%>"><%= xTempTbl(2, xIdx)%></option>
<%Next%>
