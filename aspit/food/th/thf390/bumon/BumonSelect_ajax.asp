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
'************************************************************************
'*  ファイル名	: BumonSelect_ajax.asp
'*  機能概要	: 部門セレクトボックスの中身を変更する
'*  備考		: iPad/iPhone用
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrSelTenpoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:店舗CD + 部門CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()

	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	xstrSelTenpoCd   = Trim(CStr(Request("hidSelTenpoCd")))
	
	'--------------------------------------------------------
	' 表示部門リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_部門.店舗CD"
	xSql = xSql & "     , M_部門.部門CD"
	xSql = xSql & "     , M_部門.部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId, xstrTenpoKbn, xstrKitenDay, xstrSelKigyoCd, xstrSelTenpoCd)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_部門.企業CD = WK_企業.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = WK_企業.店舗CD"
	xSql = xSql & "   AND ISNULL(M_部門.終了日付,'9999/99/99') > = '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_部門.企業CD"
	xSql = xSql & "     , M_部門.店舗CD"
	xSql = xSql & "     , M_部門.部門CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(BumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	If xstrFlgNoSelect = "1" Then
		'選択無し行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim xarrOptionTbl(2, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "選択無し"
		xarrOptionTbl(2, xintOptionIdx) = "0"
	ElseIf xstrFlgNoSelect = "2" Then
		'未設定行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim xarrOptionTbl(2, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "未設定"
		xarrOptionTbl(2, xintOptionIdx) = "0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(2, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = Right("0000" & xTempTbl(0, xIdx), 4) & Right("0000" & xTempTbl(1, xIdx), 4)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			xarrOptionTbl(2, xintOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			End If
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
	
	If xintOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	End If
%>
