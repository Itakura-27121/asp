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
<!--#INCLUDE FILE="../tnf000/inputBikou_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : inputBikou_layer_ajax.asp
'*  機能概要    : 発注書備考入力レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
	Dim apstrNouhinsaki
	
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
	apstrHacchuMotoDenpyoNo		= apRequestDataMap.GetStr("strHacchuMotoDenpyoNo")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apstrNouhinsaki				= apRequestDataMap.GetStr("strNouhinsaki")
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
	Call asMain_InputBikou_Layer()
	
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
		Call asCreateHtml_InputBikou_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_InputBikou_Layer()
'************************************************************************
'*  関数名      : Sub asMain_InputBikou_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xintDenpyoDivideKubun
	Dim xstrNouhinBikouDefault
	
	'発注元仕入先の伝票作成単位を取得
	If Not afGetDenpyoDivideKubun(xintDenpyoDivideKubun) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	'≪納品備考初期値≫を取得する
	If Not afGetNouhinBikouDefault(xstrNouhinBikouDefault) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	'備考ワークテーブルの登録
	If Not afInsertBikouWork(xintDenpyoDivideKubun, xstrNouhinBikouDefault) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	'備考一覧表示用のデータを取得する
	If Not afGetBikouWorkDataList() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
End Sub


Function afGetDenpyoDivideKubun(ByRef rintDenpyoDivideKubun)
'************************************************************************
'*  関数名      : Function afGetDenpyoDivideKubun
'*  機能概要    : 伝票分割区分を取得
'*  引数        : ByRef rintDenpyoDivideKubun : 伝票分割区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetDenpyoDivideKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [伝票分割区分]"
	xSql = xSql & " FROM [M_仕入先発注_買掛伝票番号管理] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_買掛伝票番号管理].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rintDenpyoDivideKubun, "afGetDenpyoDivideKubun(inputBikou_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rintDenpyoDivideKubun = 1
	Case Else
		'SQL_SUCCESS
		rintDenpyoDivideKubun = CInt(rintDenpyoDivideKubun)
	End Select
	Set xParameterList = Nothing
	
	afGetDenpyoDivideKubun = True
	
End Function


Function afGetNouhinBikouDefault(ByRef rstrNouhinBikouDefault)
'************************************************************************
'*  関数名      : Function afGetNouhinBikouDefault
'*  機能概要    : ≪納品備考初期値≫を取得する
'*  引数        : ByRef rstrNouhinBikouDefault : 納品備考初期値
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetNouhinBikouDefault = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [納品備考]"
	xSql = xSql & " FROM [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrNouhinBikouDefault, "afGetNouhinBikouDefault(inputBikou_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rstrNouhinBikouDefault = ""
	Case Else
		'SQL_SUCCESS
		rstrNouhinBikouDefault = cfTryCStr(rstrNouhinBikouDefault)
	End Select
	Set xParameterList = Nothing
	
	afGetNouhinBikouDefault = True
	
End Function


Function afInsertBikouWork(ByVal vintDenpyoDivideKubun, ByVal vstrNouhinBikou)
'************************************************************************
'*  関数名      : Function afInsertBikouWork
'*  機能概要    : 備考ワークテーブルの登録
'*  引数        : ByVal vintDenpyoDivideKubun : 伝票分割区分
'*  引数        : ByVal vstrNouhinBikou : 伝票分割区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xIdx2
	
	afInsertBikouWork = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注代行入力_備考] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[備考3]"
	xSql = xSql & ",[納品備考]"
	xSql = xSql & ",[仕入先発注備考ID]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " 締情報.[SESSIONID]"
	xSql = xSql & ",締情報.[作成日時]"
	xSql = xSql & ",締情報.[発注元仕入先CD]"
	xSql = xSql & ",締情報.[発注元営業所CD]"
	xSql = xSql & ",締情報.[発注先仕入先CD]"
	If vintDenpyoDivideKubun = 2 Then
		xSql = xSql & ",ISNULL([M_仕入先発注_発注先選択].[発注元仕入先CD], 0) AS 中帳合仕入先CD"
		xSql = xSql & ",ISNULL([M_仕入先発注_発注先選択].[発注元営業所CD], 0) AS 中帳合営業所CD"
	Else
		xSql = xSql & ",0 AS 中帳合仕入先CD"
		xSql = xSql & ",0 AS 中帳合営業所CD"
	End If
	If vintDenpyoDivideKubun = 3 Or vintDenpyoDivideKubun = 4 Then
		xSql = xSql & ",? AS 納品先企業CD"
		xSql = xSql & ",? AS 納品先店舗CD"
		Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	Else
		xSql = xSql & ",0 AS 納品先企業CD"
		xSql = xSql & ",0 AS 納品先店舗CD"
	End If
	If vintDenpyoDivideKubun = 4 Then
		xSql = xSql & ",? AS 発注元受信伝票番号"
		Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	Else
		xSql = xSql & ",'' AS 発注元受信伝票番号"
	End If
	xSql = xSql & ",[N_発注備考F].[備考3]"
	xSql = xSql & ",CASE WHEN ISNULL([N_発注備考F].[納品備考],'') = '' THEN ? ELSE [N_発注備考F].[納品備考] END AS [納品備考]"
	Call xParameterList.AddVarchar(vstrNouhinBikou, 50)					'納品備考, varchar(50)
	xSql = xSql & ",[N_発注備考F].[仕入先発注備考ID]"
	xSql = xSql & " FROM [WTN_発注代行入力_締情報] AS 締情報 WITH(NOLOCK)"
	If vintDenpyoDivideKubun = 2 Then
		xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先発注_発注先選択].[発注先仕入先CD] = 締情報.[発注元仕入先CD]"
		xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = 締情報.[発注元営業所CD]"
		xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = ?"
		xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	End If
	xSql = xSql & " LEFT JOIN [N_発注備考F] WITH(NOLOCK)"
	xSql = xSql & " ON [N_発注備考F].[発注元仕入先CD] = 締情報.[発注元仕入先CD]"
	xSql = xSql & " AND [N_発注備考F].[発注元営業所CD] = 締情報.[発注元営業所CD]"
	If vintDenpyoDivideKubun = 2 Then
		xSql = xSql & " AND [N_発注備考F].[中帳合仕入先CD] = ISNULL([M_仕入先発注_発注先選択].[発注元仕入先CD], 0)"
		xSql = xSql & " AND [N_発注備考F].[中帳合営業所CD] = ISNULL([M_仕入先発注_発注先選択].[発注元営業所CD], 0)"
	End If
	xSql = xSql & " AND [N_発注備考F].[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & " AND [N_発注備考F].[納品日] = 締情報.[納品日]"
	xSql = xSql & " AND [N_発注備考F].[締フラグ] = 0"
	If vintDenpyoDivideKubun = 3 Then
		xSql = xSql & " AND [N_発注備考F].[納品先企業CD] = ?"
		xSql = xSql & " AND [N_発注備考F].[納品先店舗CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	End If
	If vintDenpyoDivideKubun = 4 Then
		xSql = xSql & " AND [N_発注備考F].[納品先企業CD] = ?"
		xSql = xSql & " AND [N_発注備考F].[納品先店舗CD] = ?"
		xSql = xSql & " AND [N_発注備考F].[発注元受信伝票番号] = ?"
		Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	End If
	xSql = xSql & " WHERE 締情報.[SESSIONID] = ?"
	xSql = xSql & " AND 締情報.[作成日時] = ?"
	xSql = xSql & " AND 締情報.[締区分] = " & P_CON_SHIME_KUBUN_FALSE
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細] AS 明細 WITH(NOLOCK)"
	xSql = xSql & " WHERE 明細.[SESSIONID] = 締情報.[SESSIONID]"
	xSql = xSql & " AND 明細.[作成日時] = 締情報.[作成日時]"
	xSql = xSql & " AND 明細.[発注元仕入先CD] = 締情報.[発注元仕入先CD]"
	xSql = xSql & " AND 明細.[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_備考] AS TMP WITH(NOLOCK)"
	xSql = xSql & " WHERE TMP.[SESSIONID] = 締情報.[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = 締情報.[作成日時]"
	xSql = xSql & " AND TMP.[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertBikouWork(inputBikou_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertBikouWork = True
	
End Function

Function afGetBikouWorkDataList()
'************************************************************************
'*  関数名      : Function afGetBikouWorkDataList
'*  機能概要    : 備考一覧表示用のデータを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetBikouWorkDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 備考.[発注先仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",締情報.[納品日]"
	xSql = xSql & ",'' AS 備考1" 'TNF000では扱わなくなった
	xSql = xSql & ",'' AS 備考2" 'TNF000では扱わなくなった
	xSql = xSql & ",備考.[備考3]"
	xSql = xSql & ",備考.[納品備考]"
	xSql = xSql & " FROM [WTN_発注代行入力_備考] AS 備考 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = 備考.[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [WTN_発注代行入力_締情報] AS 締情報 WITH(NOLOCK)"
	xSql = xSql & " ON 締情報.[SESSIONID] = 備考.[SESSIONID]"
	xSql = xSql & " AND 締情報.[作成日時] = 備考.[作成日時]"
	xSql = xSql & " AND 締情報.[発注先仕入先CD] = 備考.[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理取引先 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理取引先.[仕入先CD] = 備考.[発注元仕入先CD]"
	xSql = xSql & " AND 自社管理取引先.[取引仕入先CD] = 備考.[発注先仕入先CD]"
	xSql = xSql & " WHERE 備考.[SESSIONID] = ?"
	xSql = xSql & " AND 備考.[作成日時] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_仕入先].[仕入先名称]"
	xSql = xSql & ",ISNULL(自社管理取引先.[取引仕入先自社管理CD], 備考.[発注先仕入先CD])"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetBikouWorkDataList(inputBikou_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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



Sub asCreateHtml_InputBikou_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_InputBikou_Layer()
'*  機能概要    : 発注書備考入力レイヤーHTMLを出力する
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
<form id="frmInputBikou" name="frmInputBikou">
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
</table>
<div id="idMessageBlock_InputBikou" class="nodisp">
	<div id="spanMessage_InputBikou" class="forMessage" style="text-align:center;"></div>
</div>
<% If aplngRecordCnt = 0 Then %>
<div style="width:95%; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;">備考入力可能な仕入先がありません</div>
</div>
<% Else %>
<div id="divInputBikou">
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" name="imgTempSave_InputBikou" class="img_button right" style="margin: -20px 10px 0px 0px;"
		 alt="一時保存" title="一時保存" />
	</div>
	<div class="forMessage right" style="width:100%; padding: 5px 0px;">
		<div class="right">発注入力が存在しない場合、発注書は作成されません</div>
	</div>
	<table width="850px" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="*">
		<col width="50px">
		<col width="250px">
		<col width="250px">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" nowrap>仕入先名</td>
		<td class="cell_header cell_center" nowrap>納品日</td>
		<td class="cell_header cell_center" nowrap>納品備考</td>
		<td class="cell_header cell_center" nowrap>備考</td>
	</tr>
	<%
	For xIdx = 0 To (aplngRecordCnt - 1)
		xClass = cfIIf(xIdx Mod 2 = 0, "cell_field", "cell_field_odd")
	%>
	<tr>
		<td class="<% = xClass %> cell_left" nowrap>
			<input type="hidden" id="lngHacchusakiShiiresaki_InputBikou_<% = xIdx %>" value="<% = cfHtmlEncode(aparrRecordTbl(0,xIdx)) %>">
			<% = cfHtmlEncode(aparrRecordTbl(1,xIdx)) %>
		</td>
		<td class="<% = xClass %> cell_center" nowrap>
			<% = Right(aparrRecordTbl(2,xIdx), 5) %>
		</td>
		<td class="<% = xClass %> cell_left" style="vertical-align:top;padding-top:2px;">
			<input type="text" id="strNouhinBikou_InputBikou_<% = xIdx %>" class="txtInputBikou" maxlength="50"
			 value="<% = cfHtmlEncode(aparrRecordTbl(6,xIdx)) %>" />
		</td>
		<td class="<% = xClass %> cell_left">
			<ul id="idInputBikou">
				<li><input type="text" id="strBikou3_InputBikou_<% = xIdx %>" class="txtInputBikou" maxlength="100" value="<% = cfHtmlEncode(aparrRecordTbl(5,xIdx)) %>" /></li>
			</ul>
		</td>
	</tr>
	<%
	Next
	%>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" name="imgTempSave_InputBikou" class="img_button right" style="margin: 10px 10px 0px 0px;"
		 alt="一時保存" title="一時保存" />
	</div>
	<input type="hidden" id="lngRecordCnt_InputBikou" value="<% = aplngRecordCnt %>" />
</div>
<% End If %>
</form>
<%
	'JavaScriptを出力
	Call asCreateJavascriptHtml_InputBikou_Layer()
End Sub
%>
