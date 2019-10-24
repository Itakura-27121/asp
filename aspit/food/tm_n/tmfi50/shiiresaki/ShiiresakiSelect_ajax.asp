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
'*  ファイル名	: ShiiresakiSelect_ajax.asp
'*  機能概要	: 仕入先セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrLogonKigyoCd
	Dim xstrKitenDay
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	Dim xstrSetteiTani
	Dim xstrSelTenpoCd
	'オプション配列
	' 列0:企業CD + 仕入先CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSetteiTani   = Trim(CStr(Request("hidSetteiTani")))
	xstrSelTenpoCd   = Trim(CStr(Request("hidSelTenpoCd")))
	
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT M_企業仕入先.企業CD"
	xSql = xSql & "      , M_企業仕入先.仕入先CD"
	xSql = xSql & "      , M_企業仕入先.仕入先略称"
	xSql = xSql & "   FROM M_企業仕入先 WITH(NOLOCK)"
	If xstrSetteiTani <> "3" Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 表示企業CD"
		xSql = xSql & "             , MIN(表示順) AS 表示順"
		xSql = xSql & "          FROM " & cfGetTargetMasterTableName(xstrMode) & " WITH(NOLOCK)"
		xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "           AND 表示切替日 >= '" & xstrKitenDay & "'"
		xSql = xSql & "         GROUP BY 表示企業CD"
		xSql = xSql & "       ) WK_企業"
		xSql = xSql & "    ON M_企業仕入先.企業CD = WK_企業.表示企業CD"
		xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"
	Else
		xSql = xSql & "  INNER JOIN"
		xSql = xSql & "	       (SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位,M_店舗仕入先選択.取引終了日"
		xSql = xSql & "	          FROM M_店舗仕入先選択 WITH(NOLOCK)"
		xSql = xSql & "	         INNER JOIN"
		xSql = xSql & "	               (SELECT 表示企業CD,表示店舗CD"
		xSql = xSql & "	                  FROM " & cfGetTargetMasterTableName(xstrMode) & " WITH(NOLOCK)"
		xSql = xSql & "                  WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "                    AND 表示順 = " & xstrSelTenpoCd
		xSql = xSql & "                    AND 表示切替日 >= '" & xstrKitenDay & "'"
		xSql = xSql & "	               ) WK_企業"
		xSql = xSql & "	            ON M_店舗仕入先選択.企業CD = WK_企業.表示企業CD"
		xSql = xSql & "            AND M_店舗仕入先選択.店舗CD = WK_企業.表示店舗CD"
		xSql = xSql & "        ) WK_仕入先"
		xSql = xSql & "     ON M_企業仕入先.企業CD = WK_仕入先.企業CD"
		xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_仕入先.仕入先CD"
		xSql = xSql & "  WHERE WK_仕入先.取引終了日 >= '" & xstrKitenDay & "'"
		xSql = xSql & "  ORDER BY WK_仕入先.優先順位"	
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ShiiresakiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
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
			xarrOptionTbl(0, xintOptionIdx) = Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000000" & xTempTbl(1, xIdx), 8)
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
