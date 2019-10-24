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
'*  ファイル名	: ExistsTenpoSelect_ajax.asp
'*  機能概要	: 店舗セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 13.3.19 新規作成 by tamura
'*          　　: Rev 17.6.8  店舗名リスト名称変更 by ishikawa 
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
	' 列0:店舗インデックス
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	' 列3:OPTIONのID名
	Dim xintOptionIdx
	Dim xarrOptionTbl()

	Dim xstrTenpoTankaFlg
	Dim xTableName
	Dim xExistsTable
	Dim xExistsJoinSu
	
	Set objBASP = Server.CreateObject("BASP21")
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
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	
	xstrTenpoTankaFlg= Trim(CStr(Request("hidTenpoTankaFlg")))
	xExistsTable   = objBASP.Base64(Trim(CStr(request("ExistsTable"))), 5)
	xExistsJoinSu  = Trim(CStr(Request("ExistsJoinSu")))

	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " (SELECT "
	select case xExistsJoinSu
		case "1"
			xSql = xSql & " 企業CD "
		case "2"			
			xSql = xSql & " 企業CD,店舗CD "
	end select
	xSql = xSql & " FROM " & xExistsTable 
	select case xExistsJoinSu
		case "1"
			xSql = xSql & " "
		case "2"			
			xSql = xSql & " GROUP BY 企業CD,店舗CD "
	end select
	xSql = xSql & " ) AS EXISTSTABLE"
	select case xExistsJoinSu
		case "1"
			xSql = xSql & "    ON M_店舗.企業CD=EXISTSTABLE.企業CD  "
		case "2"			
			xSql = xSql & "    ON M_店舗.企業CD=EXISTSTABLE.企業CD  "
			xSql = xSql & "    AND M_店舗.店舗CD=EXISTSTABLE.店舗CD  "
	end select
	
	if xstrLogonKigyoCd <> "" then
		xSql = xSql & "  LEFT JOIN M_企業修正"
		xSql = xSql & "     ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "  LEFT JOIN M_店舗詳細"
		xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " WHERE M_店舗.企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & xstrKitenDay & "'"
	else
		xSql = xSql & "  LEFT JOIN M_店舗詳細"
		xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,60,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	end if
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & "   AND M_店舗.企業CD = " & xstrSelKigyoCd
	End If
	Select Case CStr(xstrTenpoKbn)
		Case "0" '店舗
			xSql = xSql & "   AND 店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND 店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND 店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND 店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND 店舗区分 = 2"
	End Select

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_店舗.企業CD,M_店舗.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ExistsTenpoSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
		Case SQL_DATA_NONE
			If xstrFlgNoSelect = "1" Then
				'選択無し行を作成
				
				Response.Clear()
				Response.ContentType = "text/html"
				Response.Charset = "Shift_JIS"

			%>
			<option id="idExistsTenpoSelectoeOption_0" value="0" selected, "1")>選択無し</option>
			<%
			End If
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
		xarrOptionTbl(1, xintOptionIdx) = "全ての店舗"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		xarrOptionTbl(3, xintOptionIdx) = "idExistsTenpoSelectoeOption_0"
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
			xarrOptionTbl(3, xintOptionIdx) = "idExistsTenpoSelectoeOption_" & xTempTbl(3, xIdx)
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
