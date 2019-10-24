<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  ファイル名　　: ExistsKigyoSearch_ajax.asp
'*  機能概要　　　: 企業選択の検索処理を行う
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
Dim objBASP
Dim xIdx
Dim xSql

Dim xMode			    '(0:M_企業仕入先から取得)
Dim xblnFlagMultiple    'マルチ選択フラグ
Dim xCodeFrom		    '検索条件 - 企業CD From
Dim xCodeTo			    '検索条件 - 企業CD To
Dim xName			    '検索条件 - 企業名称
Dim xSelectedVal	    '画面情報 - 選択企業のValue値
Dim xResult
Dim xTempTbl()
Dim xDispMaxCnt
Dim xKensakuHoukou
Dim xStartNum
Dim xSearchExistsKigyoCount	'検索結果企業件数
Dim xExistsTable


	Call asMain()


Sub asMain()

On Error Resume Next

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t_Select) Then
		Exit Sub
	End If

	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")

	xMode          = Trim(CStr(Request("Mode")))
	xCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xCodeTo        = Trim(CStr(Request("CodeTo")))
	xName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xSelectedVal   = "," & Trim(CStr(Request("SelectedVal"))) & ","
	xExistsTable   = objBASP.Base64(Trim(CStr(request("ExistsTable"))), 5)
	If xCodeFrom = "" Then
		xCodeFrom = "0"
	End If
	If xCodeTo = "" Then
		xCodeTo = "99999999"
	End If
	Set objBASP = Nothing


	'抽出SQL作成
	xSql = ""
	xSql = xSql & " SELECT M_企業.企業CD"
	xSql = xSql & "       ,M_企業.企業略称"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM " & xExistsTable & " GROUP BY 企業CD) AS EXISTSTABLE"
	xSql = xSql & "  ON M_企業.企業CD=EXISTSTABLE.企業CD  "
	xSql = xSql & "  WHERE M_企業.企業CD >= " & xCodeFrom
	xSql = xSql & "    AND M_企業.企業CD <= " & xCodeTo
	If Cstr(xName) <> "" Then
		xSql = xSql & "    AND 企業略称 LIKE '%" & xName & "%'"
	End If
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xKensakuHoukou, xDispMaxCnt, xStartNum, xSearchExistsKigyoCount, xTempTbl, True)

	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
		Case SQL_DATA_NONE
			Call asCreateMessageHtml(0)
		Case SQL_DATA_DEL
			Call asCreateMessageHtml(1)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ExistsKigyoSearch_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "ExistsKigyoSelect")
			Call asCreateMessageHtml(2)
		Case Else
			'HTML作成
			Call asCreateMeisaiHtml()
	End Select

End Sub

Sub asCreateMeisaiHtml()
'************************************************************************
'*  関数名　　: Sub asCreateMeisaiHtml()
'*  機能概要　: 明細HTMLを出力
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xCurrentPage
Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xStartNum)/CInt(xDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchExistsKigyoCount + xDispMaxCnt - 1) \ xDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteExistsKigyoSearch(2, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteExistsKigyoSearch(1, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idExistsKigyoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= xSearchExistsKigyoCount%></strong>件（
		<select size="1" onchange="cfExecuteExistsKigyoSearch(1, (<% =xDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<tr>
	<td class="common_search_cell_field" style="text-align:right;" nowrap>
		<span class="forLinkText" onclick="cfOnClickSelectedExistsKigyoLink(<%= xTempTbl(0, xIdx)%>);">
			<%= xTempTbl(0, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field">
		<span class="forLinkText" onclick="cfOnClickSelectedExistsKigyoLink(<%= xTempTbl(0, xIdx)%>);">
			<%= xTempTbl(1, xIdx)%>
		</span>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub

Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*  関数名　　: Sub asCreateMessageHtml()
'*  機能概要　: メッセージ表示HTMLを出力
'*  引数　　　: xMsgCode : メッセージコード
'*  備考　　　: 
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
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
