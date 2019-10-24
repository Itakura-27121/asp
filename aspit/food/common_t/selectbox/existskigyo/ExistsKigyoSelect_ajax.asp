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
'*  ファイル名　　: ExistsKigyoSelect_ajax.asp
'*  機能概要　　　: 企業セレクトボックスの中身を変更する
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.19 新規作成 by tamura
'*          　　　: Rev 17.6.8  企業名リスト名称変更 by ishikawa 
'************************************************************************
Dim objBASP
Dim xIdx
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xMode			'(0:M_企業仕入先から取得 1:M_仕入先営業所設定から取得)
Dim xLogonShiireCd	'ﾛｸﾞｵﾝ仕入先CD
Dim xLogonEigyoCd	'ﾛｸﾞｵﾝ営業所CD
Dim xInitSelected	'初期選択値
Dim xFlgNoSelect	'(「選択無し」を 0:非表示 / 1:表示)
Dim xExistsTable

'オプション配列
' 列0:企業CD
' 列1:表示名称
' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
' 列3:OPTIONのID名
Dim xOptionIdx
Dim xOptionTbl()
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xMode          = Trim(CStr(Request("hidMode")))
	xLogonShiireCd = Trim(CStr(Request("hidLogonShiireCd")))
	xLogonEigyoCd  = Trim(CStr(Request("hidLogonEigyoCd")))
	xInitSelected  = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xFlgNoSelect   = Trim(CStr(Request("hidFlagNoSelect")))
	xExistsTable   = objBASP.Base64(Trim(CStr(request("ExistsTable"))), 5)
	
	'--------------------------------------------------------
	' 表示企業リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT M_企業.企業CD"
	xSql = xSql & "       ,M_企業.企業略称"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM " & xExistsTable & " GROUP BY 企業CD) AS EXISTSTABLE"
	xSql = xSql & "  ON M_企業.企業CD=EXISTSTABLE.企業CD  "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ExistsKigyoSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xOptionIdx = -1
	xSelectedFlag = False
	If xFlgNoSelect = "1" Then
		'選択無し行を作成
		xOptionIdx = xOptionIdx + 1
		Redim xOptionTbl(3, xOptionIdx)
		xOptionTbl(0, xOptionIdx) = "0"
		xOptionTbl(1, xOptionIdx) = "全ての企業"
		xOptionTbl(2, xOptionIdx) = "0"
		xOptionTbl(3, xOptionIdx) = "idExistsKigyoSelectoeOption_0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xOptionIdx = xOptionIdx + 1
			Redim Preserve xOptionTbl(3, xOptionIdx)
			xOptionTbl(0, xOptionIdx) = xTempTbl(0, xIdx)
			xOptionTbl(1, xOptionIdx) = xTempTbl(1, xIdx)
			xOptionTbl(2, xOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xInitSelected, "," & xOptionTbl(0, xOptionIdx) & ",") <> 0 Then
				xOptionTbl(2, xOptionIdx) = "1"
				xSelectedFlag = True
			End If
            xOptionTbl(3, xOptionIdx) = "idExistsKigyoSelectoeOption_" & xTempTbl(0, xIdx)
		Next
	End If
	
	'初期選択設定がなかった場合最初の行を初期選択
	If (xSelectedFlag = False) And (xOptionIdx <> -1) Then
		xOptionTbl(2, 0) = "1"
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xOptionTbl, 2)
%>
<option id="<%= xOptionTbl(3, xIdx)%>" value="<%= xOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xOptionTbl(2, xIdx), "1")%>><%= xOptionTbl(1, xIdx)%></option>
<%
		Next
	End if
%>
