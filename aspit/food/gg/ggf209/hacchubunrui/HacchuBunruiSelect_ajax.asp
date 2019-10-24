<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名	: HacchuBunruiSelect_ajax.asp
'*  機能概要	: 発注分類セレクトボックスの中身を変更する
'*  備考		: 
'*  更新履歴	: Rev 14.2.28 新規作成 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrSelTenpoCd
	Dim xstrSelGyotaiCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:区分(H:発注分類 G:業態発注分類) + 店舗CD(Or 業態CD) + 発注分類CD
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
	xstrSelGyotaiCd  = Trim(CStr(Request("hidSelGyotaiCd")))
	
	'--------------------------------------------------------
	' 表示発注分類リスト取得
	'--------------------------------------------------------
	xSql = ""
	If CStr(xstrSelGyotaiCd) = "0" Then
		'業態指定時は、店舗別発注分類を取得しない
	xSql = xSql & "SELECT M_発注分類.店舗CD AS 店舗業態CD"
	xSql = xSql & "     , M_発注分類.発注分類CD AS 発注分類CD"
	xSql = xSql & "     , M_発注分類.発注分類名称 AS 発注分類名称"
	xSql = xSql & "     , 0 AS 分類ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_発注分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId, xstrTenpoKbn, xstrKitenDay, xstrSelKigyoCd, xstrSelTenpoCd)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_発注分類.企業CD = WK_企業.企業CD"
	xSql = xSql & "   AND M_発注分類.店舗CD = WK_企業.店舗CD"
	xSql = xSql & " UNION "
	End If
	xSql = xSql & "SELECT M_業態発注分類.業態CD AS 店舗業態CD"
	xSql = xSql & "     , M_業態発注分類.発注分類CD AS 発注分類CD"
	xSql = xSql & "     , '(業態)' + M_業態発注分類.発注分類名称 AS 発注分類名称"
	xSql = xSql & "     , 1 AS 分類ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_業態発注分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT WK_企業.企業CD"
	xSql = xSql & "             , M_店舗.業態CD"
	xSql = xSql & "          FROM (" & cfGetSelectedTenpoSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId, xstrTenpoKbn, xstrKitenDay, xstrSelKigyoCd, xstrSelTenpoCd)
	xSql = xSql & "               ) WK_企業"
	xSql = xSql & "         INNER JOIN M_店舗"
	xSql = xSql & "            ON WK_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND WK_企業.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         GROUP BY WK_企業.企業CD"
	xSql = xSql & "                , M_店舗.業態CD"
	xSql = xSql & "       ) WK_店舗"
	xSql = xSql & "    ON M_業態発注分類.企業CD = WK_店舗.企業CD"
	xSql = xSql & "   AND M_業態発注分類.業態CD = WK_店舗.業態CD"
	If CStr(xstrSelGyotaiCd) <> "0" Then
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(VARCHAR, M_業態発注分類.企業CD), 8) "
		xSql = xSql & "       + "
		xSql = xSql & "       RIGHT('000' + CONVERT(VARCHAR, M_業態発注分類.業態CD), 4) = '" & xstrSelGyotaiCd & "'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       分類ﾌﾗｸﾞ"
	xSql = xSql & "     , 店舗業態CD"
	xSql = xSql & "     , 発注分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(HacchuBunruiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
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
			If CStr(xTempTbl(3, xIdx)) = "0" Then
				'発注分類
				xarrOptionTbl(0, xintOptionIdx) = "H" & Right("0000" & xTempTbl(0, xIdx), 4) & Right("0000" & xTempTbl(1, xIdx), 4)
			Else
				'業態発注分類
				xarrOptionTbl(0, xintOptionIdx) = "G" & Right("0000" & xTempTbl(0, xIdx), 4) & Right("0000" & xTempTbl(1, xIdx), 4)
			End If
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
	If xSelectedFlag = False and xintOptionIdx <> -1 Then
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
	else
%>
<option value="0"></option>
<%
	End If
%>
