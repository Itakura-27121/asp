<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_gensankoku_search.asp
'*  機能概要	: 原産国検索のajax処理
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*          : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xstrCodeFrom		'検索条件 - 店舗CD From
	Dim xstrCodeTo			'検索条件 - 店舗CD To
	Dim xstrName			'検索条件 - 店舗名称
	Dim xstrOrder			'検索条件 - 表示順
	Dim xintDispMaxCnt
	Dim xintKensakuHoukou
	Dim xintStartNum
	Dim xstrOptionValCsv
	Dim xResult
	Dim xTempTbl()
	Dim xSearchGensankokuCount	'検索結果店舗件数
	
	On Error Resume Next
	
	'選択済みデータ配列
	' 列0 : 連番
	' 列1 : 表示名称
	Dim apSelectedTbl()
	Dim apSelectedCnt
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrCodeFrom      = Trim(CStr(Request("hidCodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("hidCodeTo")))
	xstrName          = objBASP.Base64(Trim(CStr(Request("hidName"))), 5)
	xstrOrder         = Trim(CStr(Request("hidOrder")))
	xintDispMaxCnt    = CInt(Trim(CStr(Request("hidDispMaxCnt"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("hidKensakuHoukou"))))
	xintStartNum      = CInt(Trim(CStr(Request("hidStartNum"))))
	xstrOptionValCsv  = Trim(CStr(Request("hidOptionValCsv")))
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "999"
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 原産国一覧を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 原産国コード"
	xSql = xSql & "     , 原産国"
	xSql = xSql & "  FROM MNT_DFS原産国 WITH(NOLOCK)"
	xSql = xSql & " WHERE 原産国コード >= '" & xstrCodeFrom & "'"
	xSql = xSql & "   AND 原産国コード <= '" & xstrCodeTo & "'"
	If xstrName <> "" Then
		xSql = xSql & "   AND 検索ワード Like '%" & xstrName & "%'"
	End If
	xSql = xSql & " ORDER BY"
	Select Case xstrOrder
		Case "1"
			xSql = xSql & " 原産国コード"
		Case "2"
			xSql = xSql & " 検索ワード"
	End Select
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xintKensakuHoukou, xintDispMaxCnt, xintStartNum, xSearchGensankokuCount, xTempTbl, False)
	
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
			Call csOutputLogTxt(err.number, "(ajax_gensankoku_search.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Call asCreateMessageHtml(2)
		Case Else
			Call asCreateMeisaiHtml()
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
%>


<%
Sub asCreateMeisaiHtml()
'************************************************************************
'*  関数名		: Sub asCreateMeisaiHtml()
'*  版数		: 001
'*  機能概要	: 複数選択用明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xCurrentPage
	Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchGensankokuCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteGensankokuSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteGensankokuSearch(1, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idTenpoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><%= xSearchGensankokuCount%></strong>件（
		<select size="1" onchange="cfExecuteGensankokuSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="10%">選択</td>
	<td class="common_search_cell_header" width="20%">原産国コード</td>
	<td class="common_search_cell_header" width="*">原産国名称</td>
</tr>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<tr>
	<td class="common_search_cell_field cell_center">
		<input type="checkbox" value="<%= xTempTbl(0, xIdx)%>" onclick="afCheckGensankoku('<%= xTempTbl(0, xIdx)%>', '<%= xTempTbl(1, xIdx)%>', this.checked);" <%If Instr(xstrOptionValCsv, ("," & xTempTbl(0, xIdx) & ",")) <> 0 Then%>checked<%End If%>>
	</td>
	<td class="common_search_cell_field cell_right">
		<%= xTempTbl(0, xIdx)%>
	</td>
	<td class="common_search_cell_field">
		<%= xTempTbl(1, xIdx)%>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub
%>


<%
Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*  関数名		: Sub asCreateMessageHtml()
'*  版数		: 001
'*  機能概要	: メッセージ表示HTMLを出力
'*  引数		: xMsgCode ： メッセージコード
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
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
<table align="center" width="100%" style="margin-top:20px; margin-bottom:20px;">
<tr>
	<td align="center">
		<span class="forMessage"><%= xMsg%></span>
	</td>
</tr>
</table>
<%
End Sub
%>
