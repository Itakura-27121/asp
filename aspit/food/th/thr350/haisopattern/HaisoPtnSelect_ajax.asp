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
'*  ファイル名	: HaisoPtnSelect_ajax.asp
'*  機能概要	: 配送ﾊﾟﾀｰﾝセレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.10.14 新規作成 By 高木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelShiiresakiCd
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
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode			= Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd	= Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId			= Trim(CStr(Request("hidLogonId")))
	xstrKitenDay		= Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn		= Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected	= "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect		= Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelShiiresakiCd	= Trim(CStr(Request("hidSelShiiresakiCd")))
	
	'--------------------------------------------------------
	' 表示配送ﾊﾟﾀｰﾝリスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "       M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
	xSql = xSql & "     , M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE"
	xSql = xSql & "			M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "		AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = " & xstrSelShiiresakiCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
	xSql = xSql & "       ,M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"


	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(HaisoPtnSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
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
		xarrOptionTbl(0, xintOptionIdx) = "99999"
		xarrOptionTbl(1, xintOptionIdx) = "選択無し"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		xarrOptionTbl(3, xintOptionIdx) = "99999"
	End If
	
	'仕入先選択時、基本配送行を作成(配送部門の場合は表示しない)
	if xstrSelShiiresakiCd <> "0" and left(xstrSelShiiresakiCd,1) <> 1 then
		xintOptionIdx = xintOptionIdx + 1
		Redim Preserve xarrOptionTbl(3, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "基本配送"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		'初期選択値の場合はselectedフラグを立てる
		If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
			xarrOptionTbl(2, xintOptionIdx) = "1"
			xSelectedFlag = True
		End If
		xarrOptionTbl(3, xintOptionIdx) = "0"
	end if

	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = Right("0000" & xTempTbl(1, xIdx), 8)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			xarrOptionTbl(2, xintOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			End If
			xarrOptionTbl(3, xintOptionIdx) = Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000" & xTempTbl(1, xIdx), 4)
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
<option id="idHaisoPtnSelectorOption_<%= xarrOptionTbl(3, xIdx) %>"
	value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%>
</option>
<%
		Next
	End If
%>
