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
'*  ファイル名	: TenpoSelect_ajax.asp
'*  機能概要	: 店舗セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.6.20 新規作成 by 鈴木
'*				: Rev 11.10.14 FC区分(店舗単価適用)の判断を追加 by 高木
'*              : Rev 18.8.21 選択無し項目のラベル区分の判断を追加 by 川村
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
    Dim xstrNoSelectLabelType
	'オプション配列
	' 列0:店舗インデックス
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	' 列3:OPTIONのID名
	Dim xintOptionIdx
	Dim xarrOptionTbl()

	Dim xstrTenpoTankaFlg
	Dim xTableName
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode              = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd      = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId           = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay          = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn          = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected      = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect       = Trim(CStr(Request("hidFlagNoSelect")))
    xstrNoSelectLabelType = Trim(CStr(Request("hidNoSelectLabelType")))
	xstrSelKigyoCd        = Trim(CStr(Request("hidSelKigyoCd")))
	
	xstrTenpoTankaFlg     = Trim(CStr(Request("hidTenpoTankaFlg")))

	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 表示企業CD"
	xSql = xSql & "     , 表示店舗CD"
	xSql = xSql & "     , 表示名称"
	xSql = xSql & "     , 表示順"
	Select Case xstrMode
		Case "0"
			xSql = xSql & "  FROM MT_店舗選択表示"
			xTableName = "MT_店舗選択表示"
		Case "1"
			xSql = xSql & "  FROM MT_店舗選択表示_See"
			xTableName = "MT_店舗選択表示_See"
		Case "2"
			xSql = xSql & "  FROM MT_店舗選択表示_Sor"
			xTableName = "MT_店舗選択表示_Sor"
		Case "3"
			xSql = xSql & "  FROM MT_店舗選択表示_Svr"
			xTableName = "MT_店舗選択表示_Svr"
	End Select

	If xstrTenpoTankaFlg = "0" or xstrTenpoTankaFlg = "1" then
		xSql = xSql & "  LEFT JOIN M_店舗"
		xSql = xSql & "    ON " & xTableName & ".表示企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND " & xTableName & ".表示店舗CD = M_店舗.店舗CD"
	End If
	
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xstrMode = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
	End If
	xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & xstrSelKigyoCd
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
	
	Select Case xstrTenpoTankaFlg
		Case "0"  '店舗単価適用しない
			xSql = xSql & "   AND FC区分 = 0"
		Case "1"  '店舗単価適用する
			xSql = xSql & "   AND FC区分 = 1"
		Case else '全て
	End Select

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(TenpoSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
		Case SQL_DATA_NONE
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
		xarrOptionTbl(1, xintOptionIdx) = cfGetNoSelectLabelName(xstrNoSelectLabelType)
		xarrOptionTbl(2, xintOptionIdx) = "0"
		xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = xTempTbl(3, xIdx)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			Else
				xarrOptionTbl(2, xintOptionIdx) = "0"
			End If
			xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_" & xTempTbl(3, xIdx)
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
<option id="<%= xarrOptionTbl(3, xIdx)%>" value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	End If
%>
