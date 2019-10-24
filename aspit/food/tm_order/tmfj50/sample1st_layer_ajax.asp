<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/const.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiTest_layer_ajax.asp
'*  機能概要    : 明細テストレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	Dim xlngKigyo				'企業
	Dim xstrGyotai				'業態
	Dim xintTenpo				'店舗
	Dim xintHaisou				'配送
	Dim xstrHacchuBunrui		'発注分類
	Dim xstrShiiresaki			'仕入先
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName     = cfRequestToCStr("strLogName")
	xintList         = cfRequestToCInt("intList", 0)
	xstrListName     = cfRequestToCStrWithBASP("strListName", objBASP)
	xstrTest         = cfRequestToCStrWithBASP("strTest", objBASP)
	xintKensaku      = cfRequestToCInt("intKensaku", P_CON_MEISAI_KENSAKU_SUCCESS)
	xlngKigyo        = cfRequestToCLng("lngKigyo", 0)
	xstrGyotai       = cfRequestToCStr("strGyotai")
	xintTenpo        = cfRequestToCInt("intTenpo", 0)
	xintHaisou       = cfRequestToCInt("intHaisou", 0)
	xstrHacchuBunrui = cfRequestToCStr("strHacchuBunrui")
	xstrShiiresaki   = cfRequestToCStr("strShiiresaki")
	Set objBASP = Nothing
On Error GoTo 0
	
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
	Call asMeisaiTest_layer_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR
		'エラー発生
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	Case P_CON_MEISAI_KENSAKU_NONE
		'検索結果無し
		Call asCreateHtml_CreateMessageHtml(MSG_INF007)
	Case P_CON_MEISAI_KENSAKU_SUCCESS
		'検索成功
		Call asCreateHtml_MeisaiTest_layer()
	End Select
	
Sub asMeisaiTest_layer_ajaxMain()
	'--------------------------------------------------------
	' データ取得処理を実行
	'--------------------------------------------------------
On Error Resume Next
	For xIdx = 0 To 199999
		Redim Preserve xTemp(xIdx)
		xTemp(xIdx) = "TEST"
	Next
	If Err <> 0 Then
		Call csOutputLogTxt(err.number, "asMeisai_Search_ajaxMain(meisai_ajax_search.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrLogName)
	End If
On Error GoTo 0
	
End Sub
	
Sub asCreateHtml_MeisaiTest_layer()
'レイヤ内HTMLを作成
%>
<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<colgroup>
	<col width="300px">
	<col width="*">
</colgroup>
<tr>
	<td class="sub_cell_header cell_center">
		選択データ
	</td>
	<td class="sub_cell_field cell_right">
		(<% = xintList %>)<% = xstrListName %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		テスト入力文字列
	</td>
	<td class="sub_cell_field cell_right">
		<% = xstrTest %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		企業セレクトの値
	</td>
	<td class="sub_cell_field cell_right">
		<% = xlngKigyo %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		業態セレクトの値
	</td>
	<td class="sub_cell_field cell_right">
		<% = xstrGyotai %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		店舗セレクトの値
	</td>
	<td class="sub_cell_field cell_right">
		<% = xintTenpo %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		配送店舗セレクトの値
	</td>
	<td class="sub_cell_field cell_right">
		<% = xintHaisou %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		発注分類セレクトの値
	</td>
	<td class="sub_cell_field cell_right">
		<% = xstrHacchuBunrui %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		仕入先セレクトの値
	</td>
	<td class="sub_cell_field cell_right">
		<% = xstrShiiresaki %>
	</td>
</tr>
</table>
<%
End Sub
%>
