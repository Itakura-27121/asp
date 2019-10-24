<%@ Language=VBScript %>
<% Option Explicit %>
<!-- JyugyoinSearch_ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*	ファイル名		: JyugyoinSearch_ajax.asp
'*	機能概要		: 従業員検索画面の検索処理を行う
'*	備考			:
'*	更新履歴		: Rev 12.1.5 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim agintDispMaxCnt			'表示件数
Dim agintStartNum			'レコードナンバー
Dim agSearchJyugyoinTbl()	'検索結果従業員リスト
Dim agSearchJyugyoinCnt		'検索結果従業員件数
Dim agSearchResult
Dim agSearchJyugyoinDebugMode
	agSearchJyugyoinDebugMode = False

'Dim agParametersStr

	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: 従業員検索画面の検索メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.1.5 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xstrMode			'動作モード(0:通常、1:ｼﾞｰ、2:ｻﾞｰ、3:SVR)
Dim xstrLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
Dim xstrLogonId			'ﾛｸﾞｵﾝID
Dim xstrKigyoCd			'画面情報 - 選択企業CD
Dim xintTenpoIdx		'検索条件 - 店舗Index
Dim xintBushoCd			'検索条件 - 部署CD
Dim xstrCodeFrom		'検索条件 - 従業員CD From
Dim xstrCodeTo			'検索条件 - 従業員CD To
Dim xintCodeType		'検索条件 - 従業員CD種別
Dim xstrName			'検索条件 - 氏名
Dim xintNameType		'検索条件 - 氏名種別
Dim xstrKijunDay		'検索条件 - 基準日
Dim xintDispType		'検索条件 - 表示対象
Dim xintKensakuHoukou
Dim xOwnerKigyoCd
Dim objBASP

On Error Resume Next

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t_Select) Then
		Exit Sub
	End If

	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrMode          = Trim(CStr(Request("Mode")))
	xstrLogonKigyoCd  = Trim(CStr(Request("LogonKigyoCd")))
	xstrLogonId       = Trim(CStr(Request("LogonId")))
	xstrKigyoCd       = Trim(CStr(Request("KigyoCd")))
	xintTenpoIdx      = CInt(Trim(CStr(Request("TenpoIdx"))))
	xintBushoCd       = CInt(Trim(CStr(Request("BushoCd"))))
	xstrCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("CodeTo")))
	xintCodeType      = CInt(Trim(CStr(Request("CodeType"))))
	xstrName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xintNameType      = CInt(Trim(CStr(Request("NameType"))))
	xstrKijunDay      = Trim(CStr(Request("KijunDay")))
	xintDispType      = CInt(Trim(CStr(Request("DispType"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	agintDispMaxCnt   = CInt(Trim(CStr(Request("DispMaxCnt"))))
	agintStartNum     = CInt(Trim(CStr(Request("StartNum"))))
	Set objBASP = Nothing
	If xintCodeType = 2 Then
		If xstrCodeFrom = "" Then
			xstrCodeFrom = "0"
		End If
		If xstrCodeTo = "" Then
			xstrCodeTo = "99999999"
		End If
	End If
'	agParametersStr = ""
'	agParametersStr = agParametersStr & "動作モード=[" & xstrMode & "]\r\n"
'	agParametersStr = agParametersStr & "ﾛｸﾞｵﾝ企業CD=[" & xstrLogonKigyoCd & "]\r\n"
'	agParametersStr = agParametersStr & "ﾛｸﾞｵﾝID=[" & xstrLogonId & "]\r\n"
'	agParametersStr = agParametersStr & "選択企業CD=[" & xstrKigyoCd & "]\r\n"
'	agParametersStr = agParametersStr & "店舗Index=[" & xintTenpoIdx & "]\r\n"
'	agParametersStr = agParametersStr & "部署CD=[" & xintBushoCd & "]\r\n"
'	agParametersStr = agParametersStr & "従業員CD From=[" & xstrCodeFrom & "]\r\n"
'	agParametersStr = agParametersStr & "従業員CD To=[" & xstrCodeTo & "]\r\n"
'	agParametersStr = agParametersStr & "従業員CD種別=[" & xintCodeType & "]\r\n"
'	agParametersStr = agParametersStr & "氏名=[" & xstrName & "]\r\n"
'	agParametersStr = agParametersStr & "氏名種別=[" & xintNameType & "]\r\n"
'	agParametersStr = agParametersStr & "基準日=[" & xstrKijunDay & "]\r\n"
'	agParametersStr = agParametersStr & "表示対象=[" & xintDispType & "]\r\n"
'	agParametersStr = agParametersStr & "検索方向=[" & xintKensakuHoukou & "]\r\n"
'	agParametersStr = agParametersStr & "表示件数=[" & agintDispMaxCnt & "]\r\n"
'	agParametersStr = agParametersStr & "レコードナンバー=[" & agintStartNum & "]\r\n"
	
	If CStr(Session("wk_ComType")) = CON_TENPO Then
		xStr = "SELECT"
		xStr = xStr & " [FCｵｰﾅｰ企業CD]"
		xStr = xStr & " FROM [M_店舗]"
		xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
		xStr = xStr & " AND [店舗CD]=" & Session("WK_BrcCd")
		Select Case cfGetSearchData(xStr, xOwnerKigyoCd, True)
		Case SQL_NG,SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "(fcJyugyoinSearch_Ajax.asp):" & err.Description & "【SQL】" & xStr, "Error", "fcJyugyoinSelect")
			Call asCreateMessageHtml(2)
			Exit Sub
		Case Else
			'SQL_SUCCESS
		End Select
	End If
	
	'SQL作成
	xStr = "SELECT"
	xStr = xStr & " 所属区分"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & ",CASE 所属区分 WHEN 1 THEN 'cell_field cell_ouen' ELSE 'cell_field' END AS cellClass"
	xStr = xStr & " FROM "
	xStr = xStr & "("
	If xintDispType = 1 Or xintDispType = 3 Then
		xStr = xStr & "SELECT"
		xStr = xStr & " 0 AS 所属区分"
		xStr = xStr & ",[社員CD]"
		xStr = xStr & ",[氏名]"
		xStr = xStr & ",[応援区分]"
		xStr = xStr & ",[入社年月日]"
		xStr = xStr & ",[退社年月日]"
		xStr = xStr & " FROM [M_社員]"
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId) & ""
		xStr = xStr & ") AS TMP_店舗"
		xStr = xStr & "  ON TMP_店舗.企業CD = [M_社員].[企業CD]"
		xStr = xStr & " AND TMP_店舗.店舗CD = CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
		xStr = xStr & " AND TMP_店舗.表示切替日 > '" & xstrKijunDay & "'"
		If CStr(Session("wk_ComType")) = CON_TENPO Then
			xStr = xStr & " WHERE TMP_店舗.企業CD = " & xstrKigyoCd
			If CLng(xOwnerKigyoCd) <> 0 Then
				xStr = xStr & " AND EXISTS "
				xStr = xStr & "(SELECT * FROM [M_店舗]"
				xStr = xStr & " WHERE [M_店舗].[企業CD] = TMP_店舗.企業CD"
				xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
				xStr = xStr & " AND [M_店舗].[FCｵｰﾅｰ企業CD] = " & xOwnerKigyoCd
				xStr = xStr & ")"
				xStr = xStr & ""
			End If
			xStr = xStr & " AND TMP_店舗.店舗CD = " & Session("WK_BrcCd")
		Else
			If xintTenpoIdx > 0 Then
				xStr = xStr & " WHERE TMP_店舗.表示順 = " & xintTenpoIdx
			End If
			If xstrMode <> "3" Then
				xStr = xStr & " AND TMP_店舗.企業CD = " & xstrKigyoCd
			End If
		End If
		If xintBushoCd > 0 Then
			xStr = xStr & " AND (CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) = " & xintBushoCd
		End If
	End If
	If xintDispType = 3 Then
		xStr = xStr & " "
		xStr = xStr & "UNION ALL"
		xStr = xStr & " "
	End If
	If (xintDispType = 2 Or xintDispType = 3) And xstrMode <> "3" Then
		xStr = xStr & "SELECT"
		xStr = xStr & " 1 AS 所属区分"
		xStr = xStr & ",[社員CD]"
		xStr = xStr & ",[氏名]"
		xStr = xStr & ",[応援区分]"
		xStr = xStr & ",[入社年月日]"
		xStr = xStr & ",[退社年月日]"
		xStr = xStr & " FROM [M_社員]"
		If xintTenpoIdx > 0 Then
			xStr = xStr & " INNER JOIN ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId)
			xStr = xStr & ") AS 応援先店舗"
			xStr = xStr & "  ON 応援先店舗.企業CD = [M_社員].[企業CD]"
			xStr = xStr & " AND 応援先店舗.表示順 = " & xintTenpoIdx
		End If
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId)
		xStr = xStr & ") AS TMP_店舗"
		xStr = xStr & "  ON TMP_店舗.企業CD = [M_社員].[企業CD]"
		xStr = xStr & " AND TMP_店舗.店舗CD = CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
		xStr = xStr & " AND TMP_店舗.表示切替日 > '" & xstrKijunDay & "'"
		If CStr(Session("wk_ComType")) = CON_TENPO Then
			xStr = xStr & " WHERE TMP_店舗.企業CD = " & xstrKigyoCd
			If CLng(xOwnerKigyoCd) <> 0 Then
				xStr = xStr & " AND EXISTS "
				xStr = xStr & "(SELECT * FROM [M_店舗]"
				xStr = xStr & " WHERE [M_店舗].[企業CD] = TMP_店舗.企業CD"
				xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
				xStr = xStr & " AND [M_店舗].[FCｵｰﾅｰ企業CD] = " & xOwnerKigyoCd
				xStr = xStr & ")"
				xStr = xStr & ""
			End If
			If xintBushoCd > 0 Then
				xStr = xStr & " AND (TMP_店舗.店舗CD <> " & Session("WK_BrcCd")
				xStr = xStr & " OR (CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> " & xintBushoCd
				xStr = xStr & ")"
			Else
				xStr = xStr & " AND TMP_店舗.店舗CD <> " & Session("WK_BrcCd")
			End If
		Else
			xStr = xStr & " WHERE TMP_店舗.企業CD = " & xstrKigyoCd
			If xintTenpoIdx > 0 Then
				If xintBushoCd > 0 Then
					xStr = xStr & " AND (TMP_店舗.表示順 <> " & xintTenpoIdx
					xStr = xStr & " OR (CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> " & xintBushoCd
					xStr = xStr & ")"
				Else
					xStr = xStr & " AND TMP_店舗.表示順 <> " & xintTenpoIdx
				End If
			Else
				If xintBushoCd > 0 Then
					xStr = xStr & " AND (CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> " & xintBushoCd
				End If
			End If
		End If
		xStr = xStr & " AND [応援区分] = 1"
		If xintTenpoIdx > 0 Then
			xStr = xStr & " AND (EXISTS "
			xStr = xStr & "(SELECT * FROM [M_従業員別応援先店舗]"
			xStr = xStr & " WHERE [M_従業員別応援先店舗].[企業CD] = [M_社員].[企業CD]"
			xStr = xStr & " AND [M_従業員別応援先店舗].[社員CD] = [M_社員].[社員CD]"
			xStr = xStr & " AND [M_従業員別応援先店舗].[応援先店舗CD] = 応援先店舗.[店舗CD]"
			xStr = xStr & ") OR NOT EXISTS"
			xStr = xStr & "(SELECT * FROM [M_従業員別応援先店舗]"
			xStr = xStr & " WHERE [M_従業員別応援先店舗].[企業CD] = [M_社員].[企業CD]"
			xStr = xStr & " AND [M_従業員別応援先店舗].[社員CD] = [M_社員].[社員CD]"
			xStr = xStr & ")"
			xStr = xStr & ")"
		End If
	End If
	If (xintDispType = 2 Or xintDispType = 3) And xstrMode = "3" Then
		xStr = xStr & "SELECT"
		xStr = xStr & " 1 AS 所属区分"
		xStr = xStr & ",[社員CD]"
		xStr = xStr & ",[氏名]"
		xStr = xStr & ",[応援区分]"
		xStr = xStr & ",[入社年月日]"
		xStr = xStr & ",[退社年月日]"
		xStr = xStr & " FROM [M_社員]"
		If xintTenpoIdx > 0 Then
			xStr = xStr & " INNER JOIN ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId)
			xStr = xStr & ") AS 応援先店舗"
			xStr = xStr & "  ON 応援先店舗.企業CD = [M_社員].[企業CD]"
			xStr = xStr & " AND 応援先店舗.表示順 = " & xintTenpoIdx
		End If
		xStr = xStr & " WHERE [応援区分] = 1"
		If xintTenpoIdx > 0 Then
			xStr = xStr & " AND (EXISTS "
			xStr = xStr & "(SELECT * FROM [M_従業員別応援先店舗]"
			xStr = xStr & " WHERE [M_従業員別応援先店舗].[企業CD] = [M_社員].[企業CD]"
			xStr = xStr & " AND [M_従業員別応援先店舗].[社員CD] = [M_社員].[社員CD]"
			xStr = xStr & " AND [M_従業員別応援先店舗].[応援先店舗CD] = 応援先店舗.[店舗CD]"
			xStr = xStr & ") OR NOT EXISTS"
			xStr = xStr & "(SELECT * FROM [M_従業員別応援先店舗]"
			xStr = xStr & " WHERE [M_従業員別応援先店舗].[企業CD] = [M_社員].[企業CD]"
			xStr = xStr & " AND [M_従業員別応援先店舗].[社員CD] = [M_社員].[社員CD]"
			xStr = xStr & ")"
			xStr = xStr & ")"
		End If
		xStr = xStr & " AND EXISTS (SELECT * FROM (" & cfGetTenpoSelectSqlSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId) & ") AS TMP_店舗"
		xStr = xStr & " WHERE TMP_店舗.企業CD = [M_社員].[企業CD]"
		xStr = xStr & " AND TMP_店舗.表示切替日 > '" & xstrKijunDay & "'"
		xStr = xStr & ")"
		xStr = xStr & " AND NOT EXISTS (SELECT * FROM (" & cfGetTenpoSelectSqlSubQuery(xstrMode, xstrLogonKigyoCd, xstrLogonId) & ") AS TMP_店舗"
		xStr = xStr & " WHERE TMP_店舗.企業CD = [M_社員].[企業CD]"
		xStr = xStr & " AND TMP_店舗.店舗CD = CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
		xStr = xStr & " AND TMP_店舗.表示切替日 > '" & xstrKijunDay & "'"
		If xintTenpoIdx > 0 Then
			If xintBushoCd > 0 Then
				xStr = xStr & " AND (TMP_店舗.表示順 <> " & xintTenpoIdx
				xStr = xStr & " OR (TMP_店舗.企業CD = " & xstrKigyoCd
				xStr = xStr & " AND (CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> " & xintBushoCd & ") "
				xStr = xStr & ")"
				xStr = xStr & " AND TMP_店舗.企業CD = " & xstrKigyoCd
			Else
				xStr = xStr & " AND TMP_店舗.表示順 <> " & xintTenpoIdx
			End If
		Else
			If xintBushoCd > 0 Then
				xStr = xStr & " AND [M_社員].[企業CD] = " & xstrKigyoCd
				xStr = xStr & " AND (CASE WHEN [M_社員].[新店舗開始日] > '" & xstrKijunDay & "' THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> " & xintBushoCd
			End If
		End If
		xStr = xStr & ")"
	End If
	xStr = xStr & ") TMP"
	xStr = xStr & " WHERE [入社年月日] <= '" & xstrKijunDay & "'"
	xStr = xStr & " AND [退社年月日] >= '" & xstrKijunDay & "'"
	If xintCodeType = 2 Then
		xStr = xStr & " AND [社員CD] >= " & xstrCodeFrom
		xStr = xStr & " AND [社員CD] <= " & xstrCodeTo
	Else
		If xstrCodeFrom <> "" Then
			xStr = xStr & " AND [社員CD] = " & xstrCodeFrom
		End If
	End If
	If xstrName <> "" Then
		Select Case xintNameType
		Case 1
			xStr = xStr & " AND [氏名] Like '%" & xstrName & "%'"
		Case 2
			xStr = xStr & " AND [氏名] = '" & xstrName & "'"
		Case 3
			xStr = xStr & " AND [氏名] Like '" & xstrName & "%'"
		Case 4
			xStr = xStr & " AND [氏名] Like '%" & xstrName & "'"
		End Select
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " 所属区分"
	xStr = xStr & ",[社員CD]"
	If agSearchJyugyoinDebugMode Then
		Call csOutputLogTxt(err.number, "(fcJyugyoinSearch_Ajax.asp):" & err.Description & "【SQL】" & xStr, "Debug", "fcJyugyoinSelect")
	End If
	
	'SQL実行
	agSearchResult = cfMkSearchTbl(xStr, xintKensakuHoukou, agintDispMaxCnt, agintStartNum, agSearchJyugyoinCnt, agSearchJyugyoinTbl, True)
	
	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case agSearchResult
		Case SQL_DATA_NONE
			Call asCreateMessageHtml(0)
		Case SQL_DATA_DEL
			Call asCreateMessageHtml(1)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(fcJyugyoinSearch_Ajax.asp):" & err.Description & "【SQL】" & xStr, "Error", "fcJyugyoinSelect")
			Call asCreateMessageHtml(2)
		Case Else
			Call asCreateMeisaiHtml()
	End Select

End Sub

Sub asCreateMeisaiHtml()
'************************************************************************
'*	関数名			: Sub asCreateMeisaiHtml()
'*	機能概要		: 明細HTMLを出力
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.1.5 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xIdx
Dim xCurrentPage
Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(agintStartNum)/CInt(agintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (agSearchJyugyoinCnt + agintDispMaxCnt - 1) \ agintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (agSearchResult = BUTTON_BOTH) Or (agSearchResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteJyugyoinSearch(2, <%= agintStartNum%>);">
		<%ElseIf (agSearchResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (agSearchResult = BUTTON_BOTH) Or (agSearchResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteJyugyoinSearch(1, <%= agintStartNum%>);">
		<%ElseIf (agSearchResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idJyugyoinSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= agSearchJyugyoinCnt%></strong>件（
		<select size="1" onchange="cfExecuteJyugyoinSearch(1, (<% =agintDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="cell_header" width="20%">コード</td>
	<td class="cell_header" width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(agSearchJyugyoinTbl, 2)%>
<tr>
	<td class="<%= agSearchJyugyoinTbl(3, xIdx)%>" style="text-align:right;">
		<span class="forLinkText" onclick="cfOnClickSelectedJyugyoinLink(<%= agSearchJyugyoinTbl(1, xIdx)%>, '<%= agSearchJyugyoinTbl(2, xIdx)%>');">
			<%= agSearchJyugyoinTbl(1, xIdx)%>
		</span>
	</td>
	<td class="<%= agSearchJyugyoinTbl(3, xIdx)%>">
		<span class="forLinkText" onclick="cfOnClickSelectedJyugyoinLink(<%= agSearchJyugyoinTbl(1, xIdx)%>, '<%= agSearchJyugyoinTbl(2, xIdx)%>');">
			<%= agSearchJyugyoinTbl(2, xIdx)%>
		</span>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub

Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*	関数名			: Sub asCreateMessageHtml()
'*	機能概要		: メッセージ表示HTMLを出力
'*	引数			: xMsgCode ： メッセージコード
'*	備考			:
'*	更新履歴		: Rev 12.1.5 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xMsg
	
	Select Case xMsgCode
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case 2
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
%>
<br>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><font color="red"><%= xMsg%><font></td>
</tr>
</table>
<br>
<%
End Sub
%>
