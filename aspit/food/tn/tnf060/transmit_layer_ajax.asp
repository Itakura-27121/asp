<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf060/const.asp"-->
<!--#INCLUDE FILE="../tnf060/default_html.asp"-->
<!--#INCLUDE FILE="../tnf060/transmit_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : transmit_layer_ajax.asp
'*  機能概要    : 送信先指定レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	'■変数宣言
	Dim apRequestDataMap
	Dim apstrWorkCreateDate
	Dim apintDefault_ErrCd			'エラーコード
	Dim apstrSoushinName            '送信先(納品先名/中帳合名/発注先名)
	Dim apstrShiteiDenpyoNo         '伝票番号
	Dim apstrDenpyoCreateNouhinbi   '伝票作成時納品日
	Dim apintSoushinMethodKubun     '送信方法区分
	Dim apstrFaxNumber              'FAX番号
	Dim apstrMailAddress            'ﾒｰﾙｱﾄﾞﾚｽ
	
	Dim apintMeisaiType
	Dim apstrProcId                 '呼び出し元画面(tnf060/tnf070)
	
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
	apstrProcId                 = apRequestDataMap.GetStrNullToDefault("strProcId", "TNF060")
	apintMeisaiType				= apRequestDataMap.GetInt("intMeisaiType", P_CON_MEISAI_TYPE_SEARCH)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSoushinName		    = apRequestDataMap.GetStr("strSoushinName")
	apstrShiteiDenpyoNo		    = apRequestDataMap.GetStr("strDenpyoNo")
	apstrDenpyoCreateNouhinbi   = apRequestDataMap.GetStr("strCreateNouhinbi")
	apintDefault_ErrCd	= 0
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_Transmit_Layer()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintDefault_ErrCd
	Case 0
		'送信先指定送信表示
		Call asCreateHtml_Transmit()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_Transmit_Layer()
'************************************************************************
'*  関数名      : Sub asMain_Transmit_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------------
	' データ取得処理
	'--------------------------------------------------------
	Select Case apstrProcId
	Case "TNF060"
	    'ワークテーブルのデータを取得
	    If Not afGetSoushinData() Then
	        apintDefault_ErrCd	= P_CON_ERROR_CODE_ERROR_ELSE
	    End If
	Case "TNF070"
	    'POSTされたデータを取得
	    apintSoushinMethodKubun = apRequestDataMap.GetInt("intSoushinMethod", P_CON_SOUSHIN_METHOD_KUBUN_FAX)
	    apstrFaxNumber          = apRequestDataMap.GetStr("strFaxNumber")
	    apstrMailAddress        = apRequestDataMap.GetStr("strMailAddress")
	Case Else
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	End Select
	
	
End Sub

Function afGetSoushinData()
'************************************************************************
'*  関数名      : Function afGetSoushinData
'*  機能概要    : 送信先情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	
	Dim xSoushinsakiName
	
	afGetSoushinData = False
	
	Select Case apstrSoushinName
    Case "Nohinsaki"
        xSoushinsakiName = "納品先"
    Case "Motoshiire"
        xSoushinsakiName = "中帳合"
    Case "Hacchusaki"
        xSoushinsakiName = "発注先"
    End Select
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [" & xSoushinsakiName & "送信方法区分]"
	xSql = xSql & ",[" & xSoushinsakiName & "FAX番号]"
	xSql = xSql & ",[" & xSoushinsakiName & "メールアドレス]"
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [WTN_発注伝票一覧].[伝票作成時納品日] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	        'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	        '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	        '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)	'伝票作成時納品日, varchar(10)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSoushinData(transmit_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		apintSoushinMethodKubun = cfTryCInt(xTempTbl(0,0),P_CON_SOUSHIN_METHOD_KUBUN_FAX)
		apstrFaxNumber          = cfTryCStr(xTempTbl(1,0))
		apstrMailAddress        = cfTryCStr(xTempTbl(2,0))
	End Select
	
	Set xParameterList = Nothing
	
	afGetSoushinData = True

End Function


Sub asCreateHtml_Transmit()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiInsert_Layer()
'*  機能概要    : 送信先指定レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
Dim xTransmitName

Dim xJuchuKakuteiSoushinsakiName
Dim xJuchuKakuteiHacchubi
Dim xJuchuKakuteiNouhinbi
Dim xJuchuKakuteiReceivedDenpyoNumber
Dim xMeisaiIndex
    
    If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then

        Select Case apstrSoushinName
        Case "Nohinsaki"
            xTransmitName = "受注確定書"
        Case "Motoshiire"
            xTransmitName = "受注確定書"
        Case "Hacchusaki"
            xTransmitName = "発注書"
        End Select
    Else
        xJuchuKakuteiSoushinsakiName        = apRequestDataMap.GetStr("strJuchuKakuteiSoushinsakiName")
	    xJuchuKakuteiHacchubi               = apRequestDataMap.GetStr("strJuchuKakuteiHacchubi")
	    xJuchuKakuteiNouhinbi               = apRequestDataMap.GetStr("strJuchuKakuteiNouhinbi")
	    xJuchuKakuteiReceivedDenpyoNumber   = apRequestDataMap.GetStr("strJuchuKakuteiReceivedDenpyoNumber")
    End If
    
    xMeisaiIndex = apRequestDataMap.GetInt("intIndex", 0)
        
	
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

%>

<div id="idMessageBlock_Insert" class="nodisp" style="width:100%; padding: 10px 20px;">
	<div id="spanMessage_Insert" class="forMessage"></div>
</div>
<div id="divInsert">

    
<%If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then 
'【検索ボタン押下時の明細から起動した場合】
%>
    <table width="100%">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
    <tr>
        <td>
            伝票番号：<%=apstrShiteiDenpyoNo %>
        </td>
        <td>
            <%=xTransmitName %>
        </td>
    </tr>
    </table>
<%Else 
'【受注確定書一括送信押下時の明細から起動した場合】
%>
    <table width="100%">
	<colgroup>
		<col width="130px">
		<col width="*">
	</colgroup>
    <tr>
        <td>
            受注確定書送信先名
        </td>
        <td>
            ：<%=xJuchuKakuteiSoushinsakiName %>
        </td>
    </tr>
    <tr>
        <td>
            発注日
        </td>
        <td>
            ：<%=xJuchuKakuteiHacchubi %>
        </td>
    </tr>
    <tr>
        <td>
            納品日
        </td>
        <td>
            ：<%=xJuchuKakuteiNouhinbi %>
        </td>
    </tr>
    <tr>
        <td>
            発注元伝票番号
        </td>
        <td>
            ：<%=xJuchuKakuteiReceivedDenpyoNumber %>
        </td>
    </tr>
    </table>
<%End If %>
    <br />

	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			送信方法
		</td>
		<td class="cell_field" nowrap>
		    <select id="selTransmitMethod" style="width:200px;">
		        <option value="<%=P_CON_SOUSHIN_METHOD_KUBUN_FAX %>" <% = cfCompareToSelected(apintSoushinMethodKubun, P_CON_SOUSHIN_METHOD_KUBUN_FAX) %>>FAX</option>
		        <option value="<%=P_CON_SOUSHIN_METHOD_KUBUN_MAIL %>" <% = cfCompareToSelected(apintSoushinMethodKubun, P_CON_SOUSHIN_METHOD_KUBUN_MAIL) %>>MAIL</option>
		    </select>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			送信先
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="strTransmitLayer_Soushinsaki" class="txtName txtAlphabet" maxlength="100" value="" />
			<input type="hidden" id="strTransmitLayer_FaxNumber" value="<%=apstrFaxNumber %>" />
			<input type="hidden" id="strTransmitLayer_MailAddress" value="<%=apstrMailAddress %>" />
		</td>
	</tr>
	</table>
	<table width="100%">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
	    <td></td>
	    <td>
	        入力例：&nbsp;<span id="idTransmitLayer_InputExample"></span>
	    </td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = P_CON_IMG_BTN_TRANSMIT_OFF %>" id="img_Transmit_Layer" class="img_button right"
		 style="margin: 10px 10px 0px 0px;" alt="送信" title="送信"
		 onMouseOver="afOnMouseOverButtonImage('<%=P_CON_BUTTON_TYPE_TRANSMIT_LAYER%>', '<%=apstrSoushinName %>', <%=9999 %>)"
		 onMouseOut="afOnMouseOutButtonImage('<%=P_CON_BUTTON_TYPE_TRANSMIT_LAYER%>', '<%=apstrSoushinName %>', <%=9999 %>)"
		 onclick="if(afValidateInput_TransmitLayer('<%=apstrSoushinName %>', '<%=apstrShiteiDenpyoNo %>','<%=xMeisaiIndex %>')){
		            asMeisaiTransmit('<%=apstrSoushinName %>', '<%=apstrShiteiDenpyoNo %>', '<%=apstrDenpyoCreateNouhinbi %>', '<%=P_CON_TRANSMIT_KIDOU_KUBUN_LAYER %>');}"  />
	</div>
</div>

<%
    'Javascript読み込み
    Call asCreateJavascriptHtml_TransmitLayer()
    
End Sub
%>