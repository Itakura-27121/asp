<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xIdx
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:680px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field" colspan="1">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	<%If apintFcMode = G_CON_FC_MODE_SEE Then%>
		<tr>
			<td class="cell_header">
				企業名(R)
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idKigyoSelector" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"  value="0">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"     value="<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
	<% Else %>
			<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngLogonKigyoCd %>">
	<%End If%>
	<%If apintWkComType <> CON_TENPO Then%>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idTenpoSelector" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
				
				<input type="hidden" id="idTenpoSelect_Name" value="">
				<input type="hidden" id="idTenpoSelect_Num" value="">
			</td>
		</tr>
	<%Else%>
		<input type="hidden" id="idTenpoSelector" name="selKigyoList" value="<%= aplngLogonTempoCd %>">
		<input type="hidden" id="idTenpoSelect_Name" value="">
		<input type="hidden" id="idTenpoSelect_Num" value="">
	<%End If%>
	<tr>
		<td class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<%'従業員検索レイヤー用hidden項目 %>
			<input type="hidden" class="Id_Label"   value="idJyugyoinName">
			<input type="hidden" class="Id_Value"   value="txtJyugyoin">
			<input type="hidden" class="Id_Kigyo"   value="idKigyoSelector">
			<input type="hidden" class="Id_Tenpo"   value="idTenpoSelector">
			<input type="hidden" class="LayerTop"            value="100">
			<input type="hidden" class="LayerLeft"           value="100">
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<input type="text" id="txtJyugyoin" name="txtJyugyoin" class="txtNum8" maxlength="8">
			<input type="text" name="dummy" style="display:none;"> <!--Enter押下時、リロード防止のため-->
			<span id="idJyugyoinName"></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			研修完了日(満了日)
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="FinishDateFrom_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, "", "") %>
			</select>年
			<select id="FinishDateFrom_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, "", "") %>
			</select>月
			<select id="FinishDateFrom_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, "", "") %>
			</select>日
			<span id="FinishDateFrom_W">　</span>
			<img name="imgFinishDateFrom_Calender" id="imgFinishDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" 
			     class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　～　
			<select id="FinishDateTo_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, "", "") %>
			</select>年
			<select id="FinishDateTo_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, "", "") %>
			</select>月
			<select id="FinishDateTo_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, "", "") %>
			</select>日
			<span id="FinishDateTo_W">　</span>
			<img name="imgFinishDateTo_Calender" id="imgFinishDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>"
			     class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			<input type="hidden" id="intDateHyojiKbn" value="1" />		<!--表示区分-->
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	<input type="hidden" id="strWorkCreateDate_Dummy"		value=""/>
</div>
</form>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 帳票出力用
'--------------------------------------------------
%>
<div id="divReport" class="nodisp">
</div>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

'従業員検索レイヤー用
Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)

'研修完了項目説明レイヤー
If cfUseDescrioption("tbr310KenshuEnd") Then %>
<div id="divDescription_tbr310KenshuEnd_1" class="PopupWrapper divLayerBase" style="width:400px;height:130px;">
	<table width="415px">
	<tr><td style="width:30px;">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    </td><td width="140px" class="cell_left">
    <div class="divTitleBox3">研修完了</div>
    </td><td width="230px" class="cell_right;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	</td></tr></table>
	
    <table class="common_search_tbl_margin" style="width:400px;height:100px">
	    <tr>
	    	<td  class="cell_header cell_left" style="height:30px">
	       	    <font color="white">研修完了制御について</font>
	    	</td>
        </tr>
        <tr>
            <td align="left" class="cell_field cell_left" style="height:70px">
         		以下の場合には研修完了のチェックﾎﾞｯｸｽが表示されません。
	        	<br>
	        	・研修期間設定を達していない場合
	       		<br>
	        	・研修期間内で勤怠のエラーが存在する場合
			</td>
		</tr>
	</table>
</div>
<% End If %>

<%
End Sub
%>
