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
'*  ファイル名	: fcChikuSelect_Ajax.asp
'*  版数		: 001
'*  機能概要	: 地区セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: 2011/06/7 Ver 001 版数を001とする by 池松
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
	Dim xstrInitSelected
	Dim xarrOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	
	'--------------------------------------------------------
	' 表示部署リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_地区.企業CD"
	xSql = xSql & "     , M_地区.地区CD"
	xSql = xSql & "     , M_地区.地区名称"
	xSql = xSql & "  FROM M_地区"
	xSql = xSql & " INNER JOIN M_店舗 " 
	xSql = xSql & " ON M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 表示企業CD,表示店舗CD"
	xSql = xSql & "             , MIN(表示順) AS 表示順"
	Select Case xstrMode
		Case "0"
			xSql = xSql & "          FROM MT_店舗選択表示"
		Case "1"
			xSql = xSql & "          FROM MT_店舗選択表示_See"
		Case "2"
			xSql = xSql & "          FROM MT_店舗選択表示_Sor"
		Case "3"
			xSql = xSql & "          FROM MT_店舗選択表示_Svr"
	End Select
	xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xstrMode = "3" Then
		xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
	End If
	xSql = xSql & "           AND 表示切替日 >= '" & xstrKitenDay & "'"
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & "           AND 表示企業CD = " & xstrSelKigyoCd
	End If
	xSql =xSql & "         GROUP BY"
	xSql =xSql & "               表示企業CD,表示店舗CD"
	xSql =xSql & "       ) WK_企業"
	xSql =xSql & "    ON M_店舗.企業CD = WK_企業.表示企業CD "
	xSql =xSql & "    AND M_店舗.店舗CD = WK_企業.表示店舗CD "
	xSql =xSql & "    GROUP BY M_地区.企業CD,M_地区.地区CD,M_地区.地区名称 "
	xSql =xSql & " ORDER BY"
	xSql =xSql & "       min(WK_企業.表示順)"
	xSql =xSql & "     , M_地区.企業CD"
	xSql =xSql & "     , M_地区.地区CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(fcChikuSelect_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcChikuSelect")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xSelectedFlag = False
	'選択無し行を作成
	Redim xarrOptionTbl(2, 0)
	xarrOptionTbl(0, 0) = "0"
	xarrOptionTbl(1, 0) = "選択無し"
	xarrOptionTbl(2, 0) = "0"
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			Redim Preserve xarrOptionTbl(2, xIdx+1)
			xarrOptionTbl(0, xIdx+1) = Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000" & xTempTbl(1, xIdx), 4)
			xarrOptionTbl(1, xIdx+1) = xTempTbl(2, xIdx)
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xIdx+1) & ",") <> 0 Then
				xarrOptionTbl(2, xIdx+1) = "1"
				xSelectedFlag = True
			Else
				xarrOptionTbl(2, xIdx+1) = "0"
			End If
		Next
	End If
	'初期選択設定がなかった場合"選択無し"を初期選択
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
<option value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
	Next
%>
