<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: history_layer_ajax.asp
'*  機能概要	: オーダーブック作成支援実行履歴レイヤのajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim aparrHistoryLayer_DataTbl()		'データリスト配列
	Dim aparrHistoryLayer_DataCnt		'データリスト件数
	Dim apintHistoryLayer_DataResult	'データリスト取得結果
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	apstrLogName					= cfRequestToCStr("strLogName")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	apintHistoryLayer_DataResult = afHistory_layer_ajaxMain(aparrHistoryLayer_DataCnt, aparrHistoryLayer_DataTbl)
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintHistoryLayer_DataResult
	Case SQL_NG
		'エラー発生
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	Case SQL_DATA_NONE
		'検索結果無し
		Call asCreateHtml_CreateMessageHtml("オーダーブック作成支援実行履歴はありません。")
	Case SQL_SUCCESS
		Call asCreateHtml_History_layer_ajax()
	End Select

Function afHistory_layer_ajaxMain(ByRef rintListCnt, ByRef rstrListTbl())
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 100"
	xSql = xSql & " [処理区分]"
	xSql = xSql & ",[OB作成支援実行日時]"
	xSql = xSql & ",[最終OB反映日時]"
	xSql = xSql & ",[OB作成支援実行ﾕｰｻﾞID]"
	xSql = xSql & ",[OB反映実行ﾕｰｻﾞID]"
	xSql = xSql & ",[作成支援OB数]"
	xSql = xSql & ",[反映OB数]"
	xSql = xSql & ",[処理ID]"
	xSql = xSql & ",ISNULL([発注分類設定単位], 0) AS 発注分類設定単位"
	xSql = xSql & ",[支援単位]"
	xSql = xSql & ",[支援ﾊﾟﾀｰﾝ]"
	xSql = xSql & ",[登録方法]"
	xSql = xSql & " FROM [L_OB作成支援処理結果]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [OB作成支援実行日時] DESC"
	xSql = xSql & ",[最終OB反映日時] DESC"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD:Numeric(8, 0)
	afHistory_layer_ajaxMain = cfMkArraySearchData_Param(xSql, xParameterList, rintListCnt, rstrListTbl, "afHistory_layer_ajaxMain(history_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
End Function

Sub asCreateHtml_History_layer_ajax()
	Dim xblnIsAsp
	Dim xstrShoriId
	Dim xExecSupportDate
	Dim xExecObRegistDate
	Dim xExecSupportUserId
	Dim xExecObRegistUserId
	Dim xSupportCount
	Dim xObRegistCount
	Dim xblnIsObRegist
	Dim xLinkAction
	Dim xIdx
%>
<div class="right">過去<% = aparrHistoryLayer_DataCnt %>件分を表示</div>
<br>
<table class="tbl_radius tbl_shadow tbl_border">
<colgroup>
	<col width="130px">
	<col width="130px">
	<col width="75px">
	<col width="90px">
	<col width="90px">
	<col width="65px">
	<col width="85px">
	<col width="70px">
</colgroup>
<tr>
	<td class="sub_cell_header cell_center" nowrap>作成支援実行日時</td>
	<td class="sub_cell_header cell_center" nowrap>最終OB反映日時</td>
	<td class="sub_cell_header cell_center" nowrap>実行ユーザID</td>
	<td class="sub_cell_header cell_center" nowrap>処理ステータス</td>
	<td class="sub_cell_header cell_center" nowrap>作成支援OB数</td>
	<td class="sub_cell_header cell_center" nowrap>反映OB数</td>
	<td class="sub_cell_header cell_center" nowrap>作成支援結果</td>
	<td class="sub_cell_header cell_center" nowrap>OB反映結果</td>
</tr>
<% For xIdx = 0 To UBound(aparrHistoryLayer_DataTbl, 2)
	xblnIsAsp			= (CInt(aparrHistoryLayer_DataTbl(0, xIdx)) = 0)
	xExecSupportDate	= cfNullToDefault(aparrHistoryLayer_DataTbl(1, xIdx), "")
	xExecObRegistDate	= cfNullToDefault(aparrHistoryLayer_DataTbl(2, xIdx), "")
	xExecSupportUserId	= cfNullToDefault(aparrHistoryLayer_DataTbl(3, xIdx), "")
	xExecObRegistUserId	= cfNullToDefault(aparrHistoryLayer_DataTbl(4, xIdx), "")
	xSupportCount		= cfNullToDefault(aparrHistoryLayer_DataTbl(5, xIdx), "")
	xObRegistCount		= cfNullToDefault(aparrHistoryLayer_DataTbl(6, xIdx), "")
	xstrShoriId			= cfNullToDefault(aparrHistoryLayer_DataTbl(7, xIdx), "")
	xblnIsObRegist		= (xExecObRegistUserId <> "")
	xLinkAction = "asOnClickSupportExecuteDate(" & xstrShoriId & _
											 "," & aparrHistoryLayer_DataTbl(8, xIdx) & _
											 "," & aparrHistoryLayer_DataTbl(9, xIdx) & _
											 "," & aparrHistoryLayer_DataTbl(10, xIdx) & _
											 "," & aparrHistoryLayer_DataTbl(11, xIdx) & ")"
%>
<tr>
	<td class="sub_cell_field cell_center" nowrap>
		<% If xblnIsAsp Then %>
		<span class="forLinkText" onclick="<% = xLinkAction %>"><% = xExecSupportDate %></span>
		<% Else %>
		<% = xExecSupportDate %>
		<% End If %>
	</td>
	<td class="sub_cell_field cell_center" nowrap>
		<% = xExecObRegistDate %>
	</td>
	<td class="sub_cell_field cell_center" nowrap>
		<% = cfIIf(xblnIsObRegist, xExecObRegistUserId, xExecSupportUserId) %>
	</td>
	<td class="sub_cell_field cell_center" nowrap>
		<% = cfIIf(xblnIsObRegist, "ＯＢ反映完了", "作成支援完了") %>
	</td>
	<td class="sub_cell_field cell_right" nowrap>
		<% = xSupportCount %>
	</td>
	<td class="sub_cell_field cell_right" nowrap>
		<% = cfIIf(xblnIsObRegist, xObRegistCount, "") %>
	</td>
	<td class="sub_cell_field cell_center" nowrap>
		<% If CLng(cfNullToZero(xSupportCount)) > 0 Then %>
		<img src="<% = G_CON_IMG_BTN_FILE %>" name="imgFileSupportResult" class="img_button" alt="作成支援結果"
		 onclick="asOnClickFileSupportResult(<% = xstrShoriId %>, <% = aparrHistoryLayer_DataTbl(8, xIdx) %>)">
		<% End If %>
	</td>
	<td class="sub_cell_field cell_center" nowrap>
		<% If xblnIsObRegist And CLng(cfNullToZero(xObRegistCount)) > 0 Then %>
		<img src="<% = G_CON_IMG_BTN_FILE %>" name="imgFileObRegistResult" class="img_button" alt="OB反映結果"
		 onclick="asOnClickFileObRegistResult(<% = xstrShoriId %>, <% = aparrHistoryLayer_DataTbl(8, xIdx) %>)">
		<% End If %>
	</td>
</tr>
<% Next %>
</table>
<%
End Sub
%>
