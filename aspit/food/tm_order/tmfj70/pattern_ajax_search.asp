<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")

	apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_MeisaiSearch()
    Case Else
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
    End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
End Sub



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetWorkDataList = False
	
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"				'0
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"	'1
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"	'2
	xSql = xSql & ",[ﾕｰｻﾞID]"				'3
	xSql = xSql & ",[更新日付]"			    '4
	xSql = xSql & " FROM [M_発注点数量ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " ORDER BY [発注点数量ﾊﾟﾀｰﾝCD]"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function




Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
Dim xIdx
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
	<table width="100%" style="margin-bottom:10px;">
		<tr>
			<td><img name="imgCreateData" src="<% = G_CON_IMG_BTN_NEW_CREATE %>" alt="データ追加" title="データ追加" class="img_button img_right"></td>
		</tr>
	</table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td width="120px" class="cell_header">発注点数量パターン名称</td>
		<td width="*" class="cell_header">発注点数量パターン変更名称</td>
	</tr>
	<% If( aplngRecordCnt > 0 )Then %>
		<% For xIdx = 0 To aplngRecordCnt - 1 %>
			<tr>
				<td class="cell_field"><% = aparrRecordTbl(P_CON_COL_SURYOU_PATTERN_NAME,xIdx) %></td>
				<td class="cell_field">
					<input type="text" id="txtPatternUpdate_Name_<% = xIdx %>" 
					  value="<% = aparrRecordTbl(P_CON_COL_SURYOU_PATTERN_NAME,xIdx) %>" style="width:65%">
					<input type="hidden" id="txtPatternUpdate_Code_<% = xIdx %>" value="<% = aparrRecordTbl(P_CON_COL_SURYOU_PATTERN_CD,xIdx) %>">
				</td>
			</tr>
		<% Next %>
	<% End If %>
	</table>
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
