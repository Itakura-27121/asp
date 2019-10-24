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
'*  ファイル名	: TimezoneSelect_ajax.asp
'*  機能概要	: 時間帯名称セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.7.13 新規作成 By 池松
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
	' 列0:企業CD + 時間帯CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xstrLogonTenpoCd
	Dim xTenpoIndex
	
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

	'--------------------------------------------------------
	' 表示時間帯リスト取得
	'--------------------------------------------------------
	xSql = ""
	'店舗以外の場合はM_時間帯より取得
	If CStr(Session("wk_ComType")) = "4" Then
		'ﾛｸﾞｲﾝ店舗CD取得
		xstrLogonTenpoCd = Trim(CStr(Session("wk_BrcCd")))
		
		xSql = xSql & "SELECT ISNULL(M_時間帯業態.企業CD, M_時間帯.企業CD) AS 企業CD"
		xSql = xSql & "     , ISNULL(M_時間帯業態.出力順, M_時間帯.出力順) AS 出力順"
		xSql = xSql & "     , ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称) AS 時間帯名称"
		xSql = xSql & "  FROM M_時間帯"
		xSql = xSql & " INNER JOIN" 
		xSql = xSql & "   (SELECT 企業CD, 店舗CD, 業態CD FROM M_店舗 "
		xSql = xSql & "      INNER JOIN"
		xSql = xSql & "         (SELECT 表示企業CD"
		xSql = xSql & "                ,表示店舗CD"
		xSql = xSql & "                , MIN(表示順) AS 表示順"
		xSql = xSql & "          FROM " & cfGetTargetMasterTableName(xstrMode)
		xSql = xSql & "          WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "            AND 表示切替日 >= '" & xstrKitenDay & "'"
		xSql = xSql & "            AND 表示店舗CD = " & xstrLogonTenpoCd
		If xstrSelKigyoCd <> "0" Then
			xSql = xSql & "           AND 表示企業CD = " & xstrSelKigyoCd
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
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               表示企業CD,表示店舗CD"
		xSql = xSql & "       ) WK_店舗選択"
		xSql = xSql & "    ON M_店舗.企業CD = WK_店舗選択.表示企業CD AND M_店舗.店舗CD = WK_店舗選択.表示店舗CD) M_店舗"
		xSql = xSql & "    ON M_店舗.企業CD = M_時間帯.企業CD"
		xSql = xSql & "  LEFT JOIN M_時間帯業態 ON "
		xSql = xSql & "    M_時間帯業態.企業CD = M_店舗.企業CD AND "
		xSql = xSql & "    M_時間帯業態.業態CD = M_店舗.業態CD "
		xSql = xSql & " GROUP BY "
		xSql = xSql & "    ISNULL(M_時間帯業態.企業CD, M_時間帯.企業CD)"
		xSql = xSql & "   ,ISNULL(M_時間帯業態.出力順, M_時間帯.出力順)"
		xSql = xSql & "   ,ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称)"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "    ISNULL(M_時間帯業態.企業CD, M_時間帯.企業CD)"
		xSql = xSql & "   ,ISNULL(M_時間帯業態.出力順, M_時間帯.出力順)"
	Else
		xSql = xSql & "SELECT M_時間帯.企業CD"
		xSql = xSql & "     , M_時間帯.出力順"
		xSql = xSql & "     , M_時間帯.時間帯名称"
		xSql = xSql & "  FROM M_時間帯"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 表示企業CD"
		xSql = xSql & "             , MIN(表示順) AS 表示順"
		xSql = xSql & "          FROM " & cfGetTargetMasterTableName(xstrMode)
		xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		If xstrMode = "3" Then
			xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
		End If
		xSql = xSql & "           AND 表示切替日 >= '" & xstrKitenDay & "'"
		If xstrSelKigyoCd <> "0" Then
			xSql = xSql & "           AND 表示企業CD = " & xstrSelKigyoCd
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
		xSql =xSql & "         GROUP BY"
		xSql =xSql & "               表示企業CD"
		xSql =xSql & "       ) WK_企業"
		xSql =xSql & "    ON M_時間帯.企業CD = WK_企業.表示企業CD"
		xSql =xSql & " ORDER BY"
		xSql =xSql & "       WK_企業.表示順"
		xSql =xSql & "     , M_時間帯.企業CD"
		xSql =xSql & "     , M_時間帯.出力順"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(TimezoneSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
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
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(2, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000" & xTempTbl(1, xIdx), 4)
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
