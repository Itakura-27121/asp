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
'*  ファイル名	: CK_ShiiresakiSelect_ajax.asp
'*  機能概要	: 仕入先セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonTenpoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrKigyoKbn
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
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonTenpoCd = Trim(CStr(Request("hidLogonTenpoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrKigyoKbn     = Trim(CStr(Request("hidKigyoKbn")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_取引設定.仕入先CD"
	xSql = xSql & "     , M_仕入先.仕入先略称"
	xSql = xSql & "  FROM M_取引設定"
	xSql = xSql & " INNER JOIN M_仕入先"
	xSql = xSql & "    ON M_取引設定.仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
	xSql = xSql & "    ON M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql & "   AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD"
	If xstrKigyoKbn = "4" Then
	'--- 店舗
		xSql = xSql & " INNER JOIN M_店舗仕入先選択"
		xSql = xSql & "    ON M_取引設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_取引設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
	End If
	xSql = xSql & " WHERE M_取引設定.企業CD = " & xstrLogonKigyoCd
	If xstrKigyoKbn = "4" Then
	'--- 店舗
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & xstrLogonTenpoCd
	End If
	xSql = xSql & "   AND M_取引設定.卸在庫管理使用区分 = 1"
	xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
		
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_取引設定.仕入先CD"
	xSql = xSql & "     , M_仕入先.仕入先略称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_取引設定.仕入先CD"


	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(CK_ShiiresakiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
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
			xarrOptionTbl(0, xintOptionIdx) = xTempTbl(0, xIdx)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(1, xIdx)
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
<option id="idCK_ShiiresakiSelectoeOption_<%= xarrOptionTbl(0, xIdx) %>"
	value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%>
</option>
<%
		Next
	End If
%>
