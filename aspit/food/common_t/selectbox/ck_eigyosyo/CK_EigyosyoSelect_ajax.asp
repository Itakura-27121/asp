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
'*  ファイル名	: CK_EigyosyoSelect_ajax.asp
'*  機能概要	: 営業所セレクトボックスの中身を変更する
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
	' 列0:仕入先CD + 営業所CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	
	Dim xstrSelShiiresakiCd
	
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
	xstrSelShiiresakiCd   = Trim(CStr(Request("hidSelShiiresakiCd")))
	
	'--------------------------------------------------------
	' 表示営業所リスト取得
	'--------------------------------------------------------
	xSql = ""

	If Cstr(xstrKigyoKbn) = CON_SIIRE Then		
	'--- 仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & " SELECT"
		xSql = xSql & "		仕入先CD"
		xSql = xSql & "		,営業所CD"
		xSql = xSql & "		,営業所名称"
		xSql = xSql & " FROM"
		xSql = xSql & "		M_仕入先営業所"
		xSql = xSql & " WHERE"
		xSql = xSql & "			仕入先CD = " & xstrLogonKigyoCd
		xSql = xSql & " ORDER BY"
		xSql = xSql & "		仕入先CD"
		xSql = xSql & "		,営業所CD"

	Else
	'--- 企業本部・店舗ﾛｸﾞｲﾝ時
		
		xSql = xSql & " SELECT"
		xSql = xSql & "     M_仕入先営業所設定.仕入先CD"
		xSql = xSql & "     ,M_仕入先営業所設定.営業所CD"
		xSql = xSql & "     ,M_仕入先営業所.営業所名称"
		xSql = xSql & " FROM"
		xSql = xSql & "     M_仕入先営業所設定"
		xSql = xSql & "     INNER JOIN"
		xSql = xSql & "     M_仕入先営業所"
		xSql = xSql & "     ON"
		xSql = xSql & "         M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD"
		xSql = xSql & "     AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
		If Cstr(xstrKigyoKbn) = CON_TENPO Then
		'--- 企業店舗ログイン時
			xSql = xSql & "     INNER JOIN"
			xSql = xSql & "     M_店舗仕入先選択"
			xSql = xSql & "     ON"
			xSql = xSql & "         M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
			xSql = xSql & "     AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
			xSql = xSql & "     AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		End If
		xSql = xSql & " WHERE"
		xSql = xSql & "         M_仕入先営業所設定.企業CD = " & xstrLogonKigyoCd
		If Cstr(xstrKigyoKbn) = CON_TENPO Then
		'--- 企業店舗ログイン時
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & xstrLogonTenpoCd
		End If
		If CDbl(xstrSelShiiresakiCd) <> 0 Then
		'--- 仕入先が選択された場合（仕入先ｾﾚｸﾄとの連動）
			xSql = xSql & " AND M_仕入先営業所設定.仕入先CD = " & CDbl(xstrSelShiiresakiCd)
		End If
		xSql = xSql & " GROUP BY"
		xSql = xSql & "     M_仕入先営業所設定.仕入先CD"
		xSql = xSql & "     ,M_仕入先営業所設定.営業所CD"
		xSql = xSql & "     ,M_仕入先営業所.営業所名称"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "     M_仕入先営業所設定.仕入先CD"
		xSql = xSql & "     ,M_仕入先営業所設定.営業所CD"
	End If

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(CK_EigyosyoSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "CK_EigyosyoSelect")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	
	'DB取得項目が存在する場合配列に追加
	'--- 「全営業所」行を作成
	xintOptionIdx = xintOptionIdx + 1
	Redim xarrOptionTbl(2, xintOptionIdx)
	xarrOptionTbl(0, xintOptionIdx) = "9999"
	xarrOptionTbl(1, xintOptionIdx) = "全営業所"
	xarrOptionTbl(2, xintOptionIdx) = "0"
	If xstrFlgNoSelect = "1" Then
	'--- 設定無し行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim Preserve xarrOptionTbl(2, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "設定なし"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		'初期選択値の場合はselectedフラグを立てる
		If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
			xarrOptionTbl(2, xintOptionIdx) = "1"
			xSelectedFlag = True
		End If
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(2, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = Right("0000000" & xTempTbl(0, xIdx), 8) & Right("000" & xTempTbl(1, xIdx), 4)	'--- 仕入先CD(8)+営業所CD(4)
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
<option id="idCK_EigyosyoSelectoeOption_<%= xarrOptionTbl(0, xIdx) %>"
	value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%>
</option>
<%
		Next
	End If
%>
