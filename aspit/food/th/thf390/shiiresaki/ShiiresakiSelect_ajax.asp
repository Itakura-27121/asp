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
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelTenpoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:企業CD + 仕入先CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	
	Dim xWhereTenpo
	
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
	xstrSelTenpoCd   = Trim(CStr(Request("hidSelTenpoCd")))

	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	xWhereTenpo = ""
	If xstrSelTenpoCd <> "0" Then
		xWhereTenpo = xWhereTenpo & "	AND M_店舗仕入先選択.店舗CD = "
		xWhereTenpo = xWhereTenpo & "		("
		xWhereTenpo = xWhereTenpo & "			SELECT 表示店舗CD"
		xWhereTenpo = xWhereTenpo & "			FROM " & cfGetTargetMasterTableName(xstrMode)
		xWhereTenpo = xWhereTenpo & "			WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		If xstrMode = "3" Then
			xWhereTenpo = xWhereTenpo & "			AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
		End If
		xWhereTenpo = xWhereTenpo & "				AND 表示切替日 >= '" & xstrKitenDay & "'"
		xWhereTenpo = xWhereTenpo & "				AND 表示順 = " & xstrSelTenpoCd
		Select Case xstrTenpoKbn
		Case "0" '店舗
			xWhereTenpo = xWhereTenpo & "			AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xWhereTenpo = xWhereTenpo & "			AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xWhereTenpo = xWhereTenpo & "			AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xWhereTenpo = xWhereTenpo & "			AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xWhereTenpo = xWhereTenpo & "			AND 表示店舗区分 = 2"
		End Select		
		xWhereTenpo = xWhereTenpo & "		)"
	End If
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		M_企業仕入先.仕入先CD"
	xSql = xSql & "		,MIN(M_企業仕入先.仕入先略称) AS 仕入先名称"
	xSql = xSql & " FROM"
	xSql = xSql & "		M_企業仕入先"
	xSql = xSql & "	INNER JOIN"
	xSql = xSql & " M_店舗仕入先選択"
	xSql = xSql & "	ON"
	xSql = xSql & "		M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "	AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "	AND M_店舗仕入先選択.取引終了日 >= '" & format(cfSetDatetime(),"yyyy/mm/dd") & "'"
	xSql = xSql & " WHERE"
	xSql = xSql & "			M_企業仕入先.企業CD = " & xstrLogonKigyoCd
	xSql = xSql & xWhereTenpo
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	
	'--- UNION	'配送部門
'	xSql = xSql & " UNION"
'	xSql = xSql & " SELECT"
'	xSql = xSql & "		100000000 + M_店舗.店舗CD AS 仕入先CD"
'	xSql = xSql & "		,M_店舗.店舗名称 AS 仕入先名称"
'	xSql = xSql & " FROM"
'	xSql = xSql & "		M_店舗"
'	xSql = xSql & " WHERE"
'	xSql = xSql & "			M_店舗.企業CD = " & xstrLogonKigyoCd
'	xSql = xSql & "		AND	M_店舗.店舗区分 = 2"

	'--- ORDER BY
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"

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
		Redim xarrOptionTbl(3, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "選択無し"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		xarrOptionTbl(3, xintOptionIdx) = "0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = Right("000000000" & xTempTbl(0, xIdx), 9)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(1, xIdx)
			xarrOptionTbl(2, xintOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			End If
			xarrOptionTbl(3, xintOptionIdx) = Clng(Right("000000000" & xTempTbl(0, xIdx), 9))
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
<option id="idShiiresakiSelectoeOption_<%= xarrOptionTbl(3, xIdx) %>"
	value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%>
</option>
<%
		Next
	End If
%>
