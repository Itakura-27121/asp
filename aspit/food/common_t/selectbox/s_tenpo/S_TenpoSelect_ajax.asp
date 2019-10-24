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
'*  ファイル名　　: S_TenpoSelect_ajax.asp
'*  機能概要　　　: 店舗セレクトボックスの中身を変更する
'*  備考　　　　　: 仕入先ﾛｸﾞｲﾝ時使用
'*  更新履歴　　　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xMode			'(0:M_企業仕入先から取得 1:M_仕入先営業所設定から取得)
Dim xLogonShiireCd	'ﾛｸﾞｵﾝ仕入先CD
Dim xLogonEigyoCd	'ﾛｸﾞｵﾝ営業所CD
Dim xSelKigyoCd		'選択企業CD
Dim xInitSelected	'初期選択値
Dim xFlgNoSelect	'(「選択無し」を 0:非表示 / 1:表示)

'オプション配列
' 列0:企業CD
' 列1:表示名称
' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
Dim xOptionIdx
Dim xOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xMode          = Trim(CStr(Request("hidMode")))
	xLogonShiireCd = Trim(CStr(Request("hidLogonShiireCd")))
	xLogonEigyoCd  = Trim(CStr(Request("hidLogonEigyoCd")))
	xSelKigyoCd    = Trim(CStr(Request("hidSelKigyoCd")))
	xInitSelected  = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xFlgNoSelect   = Trim(CStr(Request("hidFlagNoSelect")))
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	Select Case CStr(xMode)
	Case "0"
		'●●M_企業仕入先から取得●●
		xSql = ""
	Case "1"
		'●●M_仕入先営業所設定から取得●●※閉店店舗対応
		xSql = ""
		xSql = xSql & " SELECT M_店舗仕入先選択.企業CD"
		xSql = xSql & "       ,M_店舗仕入先選択.店舗CD"
		xSql = xSql & "       ,M_店舗.店舗名称"
		xSql = xSql & "   FROM M_店舗仕入先選択"
		xSql = xSql & "   LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "     ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "    AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "    AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   LEFT JOIN M_企業"
		xSql = xSql & "     ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "  INNER JOIN M_店舗"
		xSql = xSql & "     ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "    AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "  LEFT JOIN M_店舗詳細"
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "  LEFT JOIN M_企業修正"
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & xLogonShiireCd
		xSql = xSql & "   AND M_店舗仕入先選択.企業CD = " & xSelKigyoCd
		If CStr(xLogonEigyoCd) = "0" Then
			xSql = xSql & " AND M_仕入先営業所設定.営業所CD IS NULL"
		Else
			xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & xLogonEigyoCd
		End If
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & " ORDER BY M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(S_TenpoSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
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
		Redim xOptionTbl(2, xOptionIdx)
		xOptionTbl(0, xOptionIdx) = "0"
		xOptionTbl(1, xOptionIdx) = "選択無し"
		xOptionTbl(2, xOptionIdx) = "0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xOptionIdx = xOptionIdx + 1
			Redim Preserve xOptionTbl(2, xOptionIdx)
			xOptionTbl(0, xOptionIdx) = xTempTbl(1, xIdx)
			xOptionTbl(1, xOptionIdx) = xTempTbl(2, xIdx)
			xOptionTbl(2, xOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xInitSelected, "," & xOptionTbl(0, xOptionIdx) & ",") <> 0 Then
				xOptionTbl(2, xOptionIdx) = "1"
				xSelectedFlag = True
			End If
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
<option value="<%= xOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xOptionTbl(2, xIdx), "1")%>><%= xOptionTbl(1, xIdx)%></option>
<%
		Next
	End if
%>
