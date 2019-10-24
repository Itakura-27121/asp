<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/default_html.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : hacchuMotoDenpyoNoList_layer_ajax.asp
'*  機能概要    : 発注元伝票番号表示レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	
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
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	aplngKigyo					= apRequestDataMap.GetLng("lngKigyo", 0)
	apintTenpo					= apRequestDataMap.GetInt("intTenpo", 0)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_HacchuMotoDenpyoNoList_Layer()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_HacchuMotoDenpyoNoList_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_HacchuMotoDenpyoNoList_Layer()
'************************************************************************
'*  関数名      : Sub asMain_HacchuMotoDenpyoNoList_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'一覧表示用のデータを取得する
	If Not afGetDenpyoNoDataList() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	Call afGetNouhinsakiName()
	
End Sub

Function afGetDenpyoNoDataList()
'************************************************************************
'*  関数名      : Function afGetDenpyoNoDataList
'*  機能概要    : 発注元伝票番号一覧表示用のデータを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetDenpyoNoDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",CASE WHEN 仕入先件数 > 1 THEN '複数仕入先あり' ELSE [M_仕入先].[仕入先名称] END AS 仕入先"
	xSql = xSql & ",CASE WHEN 仕入先件数 > 1 THEN 'red' ELSE '' END AS CLASS"
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",COUNT([発注先仕入先CD]) AS 仕入先件数"
	xSql = xSql & ",MIN([発注先仕入先CD]) AS 代表仕入先CD"
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & " [発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [納品先企業CD] = ?"
	xSql = xSql & " AND [納品先店舗CD] = ?"
	xSql = xSql & " AND [締フラグ] = 0"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = TMP.代表仕入先CD"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetDenpyoNoDataList(HacchuMotoDenpyoNoList_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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
	
	afGetDenpyoNoDataList = True
	
End Function


Sub asCreateHtml_HacchuMotoDenpyoNoList_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuMotoDenpyoNoList_Layer()
'*  機能概要    : 発注元伝票番号表示レイヤーHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	Dim xClass
	Dim xDenpyoNo
	Dim xNouhinbi
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<table>
<colgroup>
	<col width="50px">
	<col width="10px">
	<col width="*">
</colgroup>
<tr>
	<td>納品先</td>
	<td>:</td>
	<td nowrap><% = apstrNouhinsakiName %></td>
</tr>
</table>
<% If aplngRecordCnt = 0 Then %>
<div style="width:400px; margin-top:20px;">
	<div class="forMessage" style="text-align:center;"><%= MSG_INF007 %></div>
</div>
<% Else %>
<div id="divHacchuMotoDenpyoNoList">
	<span class="red">未確定の発注データのみ表示</span>
	<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<colgroup>
		<col width="80px">
		<col width="50px">
		<col width="250px">
	</colgroup>
	<tr>
		<td class="cell_header cell_center">発注元伝票番号</td>
		<td class="cell_header cell_center">納品日</td>
		<td class="cell_header cell_center">仕入先</td>
	</tr>
	<%
	For xIdx = 0 To aplngRecordCnt - 1
		xClass = cfIIf(xIdx Mod 2 = 0, "cell_field", "cell_field_odd")
		xDenpyoNo = aparrRecordTbl(0, xIdx)
		xNouhinbi = aparrRecordTbl(1, xIdx)
	%>
	<tr>
		<td class="<% = xClass %> cell_left">
			<span class="forLinkText" onclick="asSetHacchuMotoDenpyoNoFromLayer('<% = xDenpyoNo %>', '<% = xNouhinbi %>')"><% = cfNullToDefault(xDenpyoNo, "指定無し") %></span>
		</td>
		<td class="<% = xClass %> cell_center">
			<% = Right(xNouhinbi, 5) %>
		</td>
		<td class="<% = xClass %> cell_left">
			<span class="<% = aparrRecordTbl(3, xIdx) %>"><% = cfHtmlEncode(aparrRecordTbl(2, xIdx)) %></span>
		</td>
	</tr>
	<%
	Next
	%>
	</table>
</div>
<% End If %>
<%
End Sub
%>
