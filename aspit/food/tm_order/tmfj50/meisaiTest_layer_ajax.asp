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
<!--#INCLUDE FILE="../prototype_Shiiresaki/meisaiTest_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiTest_layer_ajax.asp
'*  機能概要    : 明細テストレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	'■変数宣言
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	Dim apintDefault_ErrCd			'エラーコード
	Dim apintList				'選択データの値（企業CD）
	Dim apstrListName			'選択データのテキスト（企業名称）
	Dim apstrTest				'テスト入力文字列
	Dim apintKensaku			'検索処理結果
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	
	'POSTされた値を取得
	'※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'※無い場合、BASP21は不要です
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName		= cfRequestToCStr("strLogName")
	apintList			= cfRequestToCInt("intList", 0)
	apstrListName		= cfRequestToCStrWithBASP("strListName", objBASP)
	apstrTest			= cfRequestToCStrWithBASP("strTest", objBASP)
	apintKensaku		= cfRequestToCInt("intKensaku", P_CON_MEISAI_KENSAKU_SUCCESS)
	apintDefault_ErrCd	= 0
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
	Call asMain_MeisaiTest_layer()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintKensaku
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
	
Sub asMain_MeisaiTest_layer()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiTest_layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	'--------------------------------------------------------
	' データ取得処理を実行
	'--------------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [企業CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(0, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(100, 8, 0)		'企業CD:Numeric(8, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_KigyoListCnt, aparrMeisai_KigyoList, "asMain_MeisaiTest_layer(meisaiTest_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asMain_MeisaiTest_layer(meisaiTest_layer_ajax.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
		If apblnConst_DebugMode Then
			'[L_ﾛｸﾞ]にログデータを登録してみる（パラメータ化クエリ対応版）
			Call csInsLog_Param(0, xSql, xParameterList, apintMeisai_KigyoListCnt)
		End If
	End Select
	Set xParameterList = Nothing
	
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
		(<% = apintList %>)<% = apstrListName %>
	</td>
	<td class="sub_cell_field cell_right">
		<%If apintMeisai_KigyoListCnt > 0 Then%>
		<select id="selList_MeisaiTest" style="width:100%;">
			<%Call csMakeTblList(aparrMeisai_KigyoList, apintMeisai_KigyoListCnt, 0, 1, apintList)%>
		</select>
		<%End If%>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_center">
		テスト入力文字列
	</td>
	<td class="sub_cell_field cell_right">
		<% = apstrTest %>
	</td>
	<td class="sub_cell_field cell_right">
			<input type="text" id="txtTest_MeisaiTest" value="<% = apstrTest %>"/>
	</td>
</tr>
</table>
<%
	'JavaScriptを出力
	Call asCreateJavascriptHtml_MeisaiTest_Layer()
End Sub
%>
