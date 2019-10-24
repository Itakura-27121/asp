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
<!--#INCLUDE FILE="../tnf000/changeDenpyo_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : asOpenPopupDenpyoChangeLayer.asp
'*  機能概要    : 伝票番号・納品日変更レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
	Dim aplngNouhinsakiKigyoCd
	Dim apintNouhinsakiTenpoCd
	Dim apstrDenpyoNumber
	Dim apstrOutputDenpyoNumber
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
	apstrNouhinsakiName			= apRequestDataMap.GetStr("strNouhinsakiName")
	apstrShiiresakiName         = apRequestDataMap.GetStr("strShiiresakiName")
	apdateNouhinbi              = apRequestDataMap.GetStr("strNouhinbi")
	apstrDenpyoNumber           = Replace(apRequestDataMap.GetStr("strDenpyoNumber"),"\","\\")
	apstrOutputDenpyoNumber     = apRequestDataMap.GetStr("strDenpyoNumber")
	apintDisplayCount           = apRequestDataMap.GetInt("intMeisaiDisplayCount",10)
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()

	Call asCreateHtml_ChangeDenpyo_Layer()
	
Sub asCreateHtml_ChangeDenpyo_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ChangeDenpyo_Layer()
'*  機能概要    : 発注元伝票番号・納品日変更レイヤーHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<form id="frmChangeDenpyo" name="frmChangeDenpyo">
<table>
<colgroup>
	<col width="50px">
	<col width="10px">
	<col width="*">
</colgroup>
<tr>
	<td>仕入先</td>
	<td>:</td>
	<td nowrap><% = cfHtmlEncode(apstrShiiresakiName) %></td>
</tr>
<tr>
	<td>納品先</td>
	<td>:</td>
	<td nowrap><% = apstrNouhinsakiName %></td>
</tr>
</table>


<div id="divDenpyoChange">
    <div id="divMessage_DenpyoChange" class="forMessage" style="text-align:center; margin-top: 15px; margin-bottom: 15px"></div>
	<div id="divInput_DenpyoChange">
	<table width="700px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;border-style: none;">
	<colgroup>
	    <col width="200px">
		<col width="250px">
		<col width="250px">
	</colgroup>
    <tr>
        <td></td>
		<td class="cell_header cell_center" nowrap>変更前</td>
		<td class="cell_header cell_center" nowrap>変更後</td>    
    </tr>
    <tr>
		<td class="cell_header cell_center" nowrap>発注元伝票番号</td>
		<td class="cell_field cell_center">
		<label id = "lblstrHacchuMotoDenpyoNumber"><%=apstrOutputDenpyoNumber%></label>
		</td>
		<td class="cell_field cell_center">
		    <input type="text" id="strHacchuMotoDenpyoNumber" class="txtAlphabet" maxlength="18" style="width:250px" value = "<%=apstrOutputDenpyoNumber%>"/>
		</td>
    </tr>
    <tr>
		<td class="cell_header cell_center" nowrap>納品日</td>
		<td class="cell_field cell_center">
		<label id = "lblChangeNouhinbi"><%=apdateNouhinbi & " (" & Left(WeekdayName(WeekDay(apdateNouhinbi, 1)),1) & ")"%></label>
		</td>
		<td class="cell_field">
			<select id="dateChangeNouhinbi_Y" aspitdate="true">
				<% Call csMakeNumberList(Year(Now), P_CON_MAX_YEAR, 4, cfYear(apdateNouhinbi), Null) %>
			</select>年
			<select id="dateChangeNouhinbi_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinbi), Null) %>
			</select>月
			<select id="dateChangeNouhinbi_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinbi), Null) %>
			</select>日
			<span id="dateChangeNouhinbi_W">　</span>
			<img id="imgChangeNouhinbi_Calender" name="imgChangeNouhinbi_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"
			 />
		</td>           
    </tr>    
	</table>

	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" id="imgInsert_ChangeDenpyo" name="imgInsert_ChangeDenpyo" class="img_button right" style="margin: 10px 10px 0px 0px;"
		 alt="登録" title="登録" />
	</div>
	<input type="hidden" id="hidstrLogName"             value="<%=apstrLogName %>" />	
	<input type="hidden" id="intMeisaiDisplayCount"     value= "<%=apintDisplayCount%>" />
	<input type="hidden" id="hidlngNouhinsakiKigyoCd"   value="<%=apRequestDataMap.GetLng("strNouhinsaki", 0) %>" />
	<input type="hidden" id="hidintNouhinsakiTenpoCd"   value="<%=apRequestDataMap.GetInt("intNouhinsakiTenpoCd",0) %>" />
	<input type="hidden" id="hidstrNouhinsakiName"      value="<%=apstrNouhinsakiName %>" />
	<input type="hidden" id="hidlngShiiresakiCd"        value="<%=apRequestDataMap.GetLng("lngShiiresakiCd",0) %>" />
	<input type="hidden" id="hidstrShiiresakiName"      value="<%=apstrShiiresakiName %>" />
	<input type="hidden" id="strChokkinHacchuShimeTime"			value="<% = apRequestDataMap.GetStr("strChokkinHacchuShimeTime") %>" />
	<input type="hidden" id="strChokkinHacchuShimeDate"			value="<% = apRequestDataMap.GetStr("strChokkinHacchuShimeDate") %>" />
    <input type="hidden" id="strChokkinHacchuShimeWeek"			value="<% = apRequestDataMap.GetStr("strChokkinHacchuShimeWeek") %>" />
    <input type="hidden" id="strBeforeDenpyoNumber"      value="<%=apstrOutputDenpyoNumber %>" />
    <input type="hidden" id="dateBeforeNouhinbi"      value="<%=apdateNouhinbi %>" />
	</div>
</div>
</form>
<%
	'JavaScriptを出力
	Call asCreateJavascriptHtml_ChangeDenpyo_Layer()
End Sub
%>