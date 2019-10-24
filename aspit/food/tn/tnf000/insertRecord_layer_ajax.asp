<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/default_html.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : insertRecord_layer_ajax.asp
'*  機能概要    : 食材コード無し行追加レイヤーのajax処理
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
	Call asMain_InsertRecord_Layer()
	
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
		Call asCreateHtml_InsertRecord_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_InsertRecord_Layer()
'************************************************************************
'*  関数名      : Sub asMain_InsertRecord_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		Exit Sub
	End If
	
End Sub


Sub asCreateHtml_InsertRecord_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_InsertRecord_Layer()
'*  機能概要    : 食材コード無し行追加レイヤーHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<form id="frmInsertRecord" name="frmInsertRecord">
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
<div id="idMessageBlock_InsertRecord" class="nodisp">
	<div id="spanMessage_InsertRecord" class="forMessage" style="text-align:center;"></div>
</div>
<div id="divInsertRecord">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpenerSecond_TN">
			<span class="LayerTitle">発注先仕入先</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_TextField" value="strHacchuSakiShiiresakiText_InsertRecord" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" nowrap>
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="strHacchuSakiShiiresakiText_InsertRecord" maxlength="20" class="txtAlphabet" style="width: 120px;"
					 value="" onblur="cfExecuteTextSearch_strHacchuSakiShiiresakiText_InsertRecord();" />
					<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InsertRecord_IdLabel"   value="strHacchuSakiShiiresakiText_InsertRecord_Label">
					<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InsertRecord_IdSelect"  value="strHacchuSakiShiiresakiText_InsertRecord_Select">
					<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InsertRecord_InitValue" value="0">
				</td>
				<td>
					<span id="strHacchuSakiShiiresakiText_InsertRecord_Label"></span>
					<select id="strHacchuSakiShiiresakiText_InsertRecord_Select" style="display:none;width:100%" onChange="asChangeHacchuSakiShiiresaki_InsertRecord();" >
						<option value=""></option>
					</select>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<tbody id="tbodyMeisai_InsertRecord">
	<tr>
		<td class="cell_header cell_center" style="width:115px">企業食材コード</td>
		<td class="cell_header cell_center" style="width:385px">食材名</td>
		<td class="cell_header cell_center" style="width:150px">規格</td>
		<td class="cell_header cell_center" style="width:40px">入数</td>
	</tr>
	<tr>
		<td class="cell_field cell_center">
			<input type="text" id="strKigyoCode_InsertRecord_0" class="txt_100per" maxlength="13" value="" />
		</td>
		<td class="cell_field cell_center">
			<input type="text" id="strShokuzaiName_InsertRecord_0" class="txt_100per" maxlength="50" value="" />
		</td>
		<td class="cell_field cell_center">
			<input type="text" id="strKikaku_InsertRecord_0" class="txt_100per" maxlength="20" value="" />
		</td>
		<td class="cell_field cell_center">
			<input type="text" id="curIrisu_InsertRecord_0" class="txtNum5" maxlength="4" value="" />
		</td>
	</tr>
	</tbody>
	</table>
	<input type="hidden" id="intRecordCount_InsertRecord" value="<%= 1 %>">

	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" name="imgAddRow_InsertRecord" class="img_button left" style="margin: 10px 10px 0px 0px;"
		 alt="行追加" title="行追加" />
	</div>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" name="imgTempSave_InsertRecord" class="img_button right" style="margin: 10px 10px 0px 0px;"
		 alt="一時保存" title="一時保存" />
	</div>
	<table class="nodisp">
	<tbody id="tbodyBase_InsertRecord">
		<tr>
			<td class="cell_field cell_center">
				<input type="text" class="strKigyoCode_InsertRecord txt_100per" maxlength="13" value="" />
			</td>
			<td class="cell_field cell_center">
				<input type="text" class="strShokuzaiName_InsertRecord txt_100per" maxlength="50" value="" />
			</td>
			<td class="cell_field cell_center">
				<input type="text" class="strKikaku_InsertRecord txt_100per" maxlength="20" value="" />
			</td>
			<td class="cell_field cell_center">
				<input type="text" class="curIrisu_InsertRecord txtNum5" maxlength="4" value="" />
			</td>
		</tr>
	</tbody>
	</table>
</div>
</form>
<%
End Sub
%>
