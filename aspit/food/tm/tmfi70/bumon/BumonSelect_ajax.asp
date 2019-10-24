<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="../const.asp"-->
<%
'************************************************************************
'*  ファイル名	: BumonSelect_ajax.asp
'*  機能概要	: 部門セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrSelTenpoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKessanDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:店舗CD + 部門CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xParameterList

	Set xParameterList = New ParameterList

	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKessanDay    = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	xstrSelTenpoCd   = Trim(CStr(Request("hidSelTenpoCd")))
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------------
	' 表示部門リスト取得
	'--------------------------------------------------------
	xSql = ""
	If CLng(xstrSelTenpoCd) <> 0 Then
		xSql = xSql & "SELECT M_部門.店舗CD"
	Else
		xSql = xSql & "SELECT 0"
	End If
	xSql = xSql & "     , M_部門.部門CD"
	xSql = xSql & "     , '(' + CAST(M_部門.部門CD AS VARCHAR)  + ') ' + M_部門.部門名称 AS 部門名称"
	xSql = xSql & "  FROM M_部門"

	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "              SELECT "
	xSql = xSql & "                     表示企業CD "
	xSql = xSql & "                    ,表示店舗CD "
	xSql = xSql & "                FROM MT_店舗選択表示 "
	xSql = xSql & "               WHERE ﾛｸﾞｵﾝ企業CD = ? "
	Call xParameterList.AddNumeric(xstrLogonKigyoCd, 8, 0)
	If CLng(xstrSelTenpoCd) <> 0 Then
		xSql = xSql & "                 AND 表示店舗CD = ? "
		Call xParameterList.AddNumeric(xstrSelTenpoCd, 4, 0)
	End If
	xSql = xSql & "                 AND 表示切替日 >= ? "
	Call xParameterList.AddVarchar(xstrKessanDay, 10)
	xSql = xSql & "            GROUP BY "
	xSql = xSql & "                     表示企業CD"
	xSql = xSql & "                    ,表示店舗CD"
	xSql = xSql & "            ) WK_表示店舗 "

	xSql = xSql & " ON     M_部門.企業CD = WK_表示店舗.表示企業CD "
	xSql = xSql & "    AND M_部門.店舗CD = WK_表示店舗.表示店舗CD "

	xSql = xSql & " WHERE M_部門.終了日付 >= ? "
	Call xParameterList.AddVarchar(xstrKessanDay, 10)

	If CLng(xstrSelTenpoCd) = 0 Then
		xSql = xSql & " GROUP BY M_部門.部門CD "
		xSql = xSql & "         ,M_部門.部門名称 "
	End If

	xSql = xSql & " ORDER BY M_部門.部門CD "
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl,"(BumonSelect_ajax.asp)","Error",apblnConst_DebugMode)
		Case SQL_NG
			Response.End()
	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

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
			xarrOptionTbl(0, xintOptionIdx) = Right("0000" & xTempTbl(1, xIdx), 4)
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
		If CInt(xTempCnt) > 0 Then
			xarrOptionTbl(2, 0) = "1"
		End If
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
