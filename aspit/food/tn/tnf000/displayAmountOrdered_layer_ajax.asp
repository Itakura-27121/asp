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
'*  ファイル名  : displayAmountOrdered_layer_ajax.asp
'*  機能概要    : 発注済数量表示レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'*              : Rev 16.2.9    No.15_044 国分発注代行アップロード 納品日での絞込対応 by 末永
'************************************************************************
	'■変数宣言
	Dim apstrIdx
	Dim apstrNouhinsaki
	Dim apstrHacchusaki
	Dim apstrShokuzaiName
	Dim apstrNouhinDate
	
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
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apstrIdx					= apRequestDataMap.GetStr("intIndex")
	apstrNouhinsaki				= apRequestDataMap.GetStr("strNouhinsaki")
	apstrHacchusaki				= apRequestDataMap.GetStr("strHacchusaki_" & apstrIdx)
	apstrShokuzaiCode			= apRequestDataMap.GetStr("strShokuzaiCode_" & apstrIdx)
	apstrShokuzaiName			= apRequestDataMap.GetStr("strShokuzaiName_" & apstrIdx)
	apstrNouhinDate				= apRequestDataMap.GetStr("strNouhinDate_" & apstrIdx)
	aplngKigyo					= apRequestDataMap.GetLng("lngKigyo", 0)
	apintTenpo					= apRequestDataMap.GetInt("intTenpo", 0)
	apstrHacchuMotoDenpyoNo		= apRequestDataMap.GetStr("strHacchuMotoDenpyoNo")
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
	Call asMain_DisplayAmountOrdered_Layer()
	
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
		Call asCreateHtml_DisplayAmountOrdered_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_DisplayAmountOrdered_Layer()
'************************************************************************
'*  関数名      : Sub asMain_DisplayAmountOrdered_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'備考一覧表示用のデータを取得する
	If Not afGetBikouWorkDataList() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
End Sub

Function afGetBikouWorkDataList()
'************************************************************************
'*  関数名      : Function afGetBikouWorkDataList
'*  機能概要    : 備考一覧表示用のデータを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 16.2.9    No.15_044 国分発注代行アップロード 納品日での絞込対応 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetBikouWorkDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE [N_発注F].[直倉区分] WHEN 1 THEN [N_発注F_締履歴].[買掛伝票番号] WHEN 2 THEN '' END AS 発注No"
	xSql = xSql & ",RIGHT([N_入出荷予定伝票HF].[発注日], 5)"
	xSql = xSql & ",[N_発注F].[直倉区分]"
	xSql = xSql & ",[N_発注F].[発注数量]"
	xSql = xSql & ",CASE [発注単位区分] WHEN 1 THEN ケース単位.[単位名称] WHEN 2 THEN バラ単位.[単位名称] END AS 発注単位"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [N_発注F_締履歴] WITH(NOLOCK)"
	xSql = xSql & " ON [N_発注F_締履歴].[仕入先発注ID] = [N_発注F].[仕入先発注ID]"
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF] WITH(NOLOCK)"
	xSql = xSql & " ON [N_入出荷予定伝票HF].[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = [N_発注F_締履歴].[買掛伝票番号]"
	xSql = xSql & " AND [N_入出荷予定伝票HF].[伝票作成時納品日] = [N_発注F].[納品日]"
	xSql = xSql & " LEFT JOIN [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [N_発注F].[発注元仕入先食材CD]"
	xSql = xSql & " LEFT JOIN [M_単位] AS ケース単位 WITH(NOLOCK)"
	xSql = xSql & " ON ケース単位.[単位CD] = [M_業者食材].[ケース発注単位CD]"
	xSql = xSql & " LEFT JOIN [M_単位] AS バラ単位 WITH(NOLOCK)"
	xSql = xSql & " ON バラ単位.[単位CD] = [M_業者食材].[バラ発注単位CD]"
	xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = ?"
    xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
    xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
	xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
	xSql = xSql & " AND [N_発注F].[発注元受信伝票番号] = ?"
    xSql = xSql & " AND [N_発注F].[納品日] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
    Call xParameterList.AddVarchar(apstrNouhinDate, 10)		        '納品日, varchar(10)
	xSql = xSql & " AND [N_発注F].[締フラグ] = 1"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細] AS 明細 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報] AS 締情報 WITH(NOLOCK)"
	xSql = xSql & " ON 締情報.[SESSIONID] = 明細.[SESSIONID]"
	xSql = xSql & " AND 締情報.[作成日時] = 明細.[作成日時]"
	xSql = xSql & " AND 締情報.[発注元仕入先CD] = 明細.[発注元仕入先CD]"
	xSql = xSql & " WHERE 明細.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 明細.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND ("
	xSql = xSql & "([N_発注F].[発注元仕入先食材CD] > ''  AND 明細.[発注元仕入先食材CD] = [N_発注F].[発注元仕入先食材CD])"
	xSql = xSql & " OR "
	xSql = xSql & "([N_発注F].[発注元仕入先食材CD] = ''  AND 明細.[食材名称] = [N_発注F].[食材名称])"
	xSql = xSql & ")"
	xSql = xSql & " AND 締情報.[納品日] = [N_発注F].[納品日]"
	xSql = xSql & " AND 明細.[SESSIONID] = ?"
	xSql = xSql & " AND 明細.[作成日時] = ?"
	xSql = xSql & " AND 明細.[発注元仕入先CD] = ?"
	xSql = xSql & " AND 明細.[発注元仕入先食材CD] = ?"
	xSql = xSql & " AND 明細.[食材名称] = ?"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY [N_発注F].[更新日付]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShokuzaiCode, 20)			'発注元仕入先食材CD, varchar(20)
	Call xParameterList.AddVarchar(apstrShokuzaiName, 50)			'食材名称, varchar(50)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetBikouWorkDataList(displayAmountOrdered_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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
	
	afGetBikouWorkDataList = True
	
End Function


Sub asCreateHtml_DisplayAmountOrdered_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DisplayAmountOrdered_Layer()
'*  機能概要    : 発注済数量表示レイヤーHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	Dim xClass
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
	<td nowrap><% = apstrNouhinsaki %></td>
</tr>
<tr>
	<td>発注先</td>
	<td>:</td>
	<td nowrap><% = apstrHacchusaki %></td>
</tr>
<tr>
	<td>食材名</td>
	<td>:</td>
	<td nowrap><% = apstrShokuzaiName %></td>
</tr>
<tr>
	<td>納品日</td>
	<td>:</td>
	<td nowrap><% = Right(apstrNouhinDate, 5) %></td>
</tr>
</table>
<div id="divDisplayAmountOrdered">

	<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<colgroup>
		<col width="80px">
		<col width="50px">
		<col width="70px">
		<col width="80px">
		<col width="50px">
	</colgroup>
	<tr>
		<td class="cell_header cell_center">発注No</td>
		<td class="cell_header cell_center">発注日</td>
		<td class="cell_header cell_center">直倉区分</td>
		<td class="cell_header cell_center">発注済数量</td>
		<td class="cell_header cell_center">単位</td>
	</tr>
	<%
	For xIdx = 0 To aplngRecordCnt - 1
		xClass = cfIIf(xIdx Mod 2 = 0, "cell_field", "cell_field_odd")
	%>
	<tr>
		<td class="<% = xClass %> cell_left"><% = cfHtmlEncode(aparrRecordTbl(0, xIdx)) %></td>
		<td class="<% = xClass %> cell_center"><% = cfHtmlEncode(aparrRecordTbl(1, xIdx)) %></td>
		<td class="<% = xClass %> cell_center"><% = afGetChokuKuraKubunName(aparrRecordTbl(2, xIdx)) %></td>
		<td class="<% = xClass %> cell_right"><% = afFormatAmount(aparrRecordTbl(3, xIdx)) %></td>
		<td class="<% = xClass %> cell_center"><% = cfHtmlEncode(aparrRecordTbl(4, xIdx)) %></td>
	</tr>
	<%
	Next
	%>
	</table>
</div>
<%
End Sub
%>
