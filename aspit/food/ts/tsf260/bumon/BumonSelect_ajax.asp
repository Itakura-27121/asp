<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<%
'************************************************************************
'*  モジュール名	: BumonSelect_ajax.asp
'*  機能概要		: 部門セレクトボックスの中身を変更する
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Dim objBASP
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
	' 列0:企業CD + 部門CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(BumonSelect_ajax.asp):" & err.Description, "Error", "selectbox")
		Response.End()
	End If
	
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = "," & objBASP.Base64(Trim(CStr(Request("hidInitSelected"))), 5) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	Set objBASP = Nothing
	
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(BumonSelect_ajax.asp):" & err.Description, "Error", "selectbox")
		Response.End()
	End If
On Error Goto 0
	
	'--------------------------------------------------------
	' 表示部門リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_部門.部門CD"
	xSql = xSql & "     , M_部門.部門名称"
	xSql = xSql & "  FROM M_部門"
	If xstrMode = "0" And (Trim(Session("wk_ComType")) = CON_TENPO) Then
		xSql = xSql & " WHERE M_部門.企業CD = " & Trim(Session("wk_ComCd"))
		xSql = xSql & "   AND M_部門.店舗CD = " & Trim(Session("wk_BrcCd"))
		xSql = xSql & "   AND M_部門.終了日付 >= '" & xstrKitenDay & "'"
	Else
		xSql = xSql & "  INNER JOIN"
		xSql = xSql & "       (SELECT 表示企業CD"
		xSql = xSql & "             , 表示店舗CD"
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
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               表示企業CD"
		xSql = xSql & "             , 表示店舗CD"
		xSql = xSql & "       ) WK_表示店舗"
		xSql = xSql & "    ON WK_表示店舗.表示企業CD = M_部門.企業CD"
		xSql = xSql & "   AND WK_表示店舗.表示店舗CD = M_部門.店舗CD"
		xSql = xSql & " WHERE M_部門.終了日付 >= '" & xstrKitenDay & "'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_部門.部門CD"
	xSql = xSql & "     , M_部門.部門名称"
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
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(2, xintOptionIdx)
			'value : 部門CD4桁０埋め+部門名称
			'text  : (部門CD)+部門名称
			xarrOptionTbl(0, xintOptionIdx) = Right("0000" & xTempTbl(0, xIdx), 4) & xTempTbl(1, xIdx)
			xarrOptionTbl(1, xintOptionIdx) = "(" & xTempTbl(0, xIdx) & ")" & xTempTbl(1, xIdx)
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
