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
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする by 鈴木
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
	Dim xarrOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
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
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xCol
	Dim xSelectedFlag
	xCol = -1
	xSelectedFlag = False
	If xstrFlgNoSelect = "1" Then
		'選択無し行を作成
		xCol = xCol + 1
		Redim xarrOptionTbl(3, xCol)
		xarrOptionTbl(0, xCol) = "0"
		xarrOptionTbl(1, xCol) = "選択無し"
		xarrOptionTbl(2, xCol) = "0"
		xarrOptionTbl(3, xCol) = "idTenpoSelectoeOption_0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xCol = xCol + 1
			Redim Preserve xarrOptionTbl(3, xCol)
			xarrOptionTbl(0, xCol) = xTempTbl(3, xIdx)
			xarrOptionTbl(1, xCol) = xTempTbl(2, xIdx)
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xCol) & ",") <> 0 Then
				xarrOptionTbl(2, xCol) = "1"
				xSelectedFlag = True
			Else
				xarrOptionTbl(2, xCol) = "0"
			End If
			xarrOptionTbl(3, xCol) = "idTenpoSelectoeOption_" & xTempTbl(3, xIdx)
		Next
	End If
	
	'初期選択設定がなかった場合最初の行を初期選択
	If xSelectedFlag = False Then
		xarrOptionTbl(2, 0) = "1"
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option id="<%= xarrOptionTbl(3, xIdx)%>" value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
	Next
%>
