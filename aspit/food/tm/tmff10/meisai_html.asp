<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xIdx
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku" onsubmit="return false">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100px">
		<col width="150px">
		<col width="100px">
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
		<td class="cell_header">
			設定単位
		</td>
		<td class="cell_field" colspan="1">
			<label for="blnAllTenpoCommon"><input type="checkbox" id="blnAllTenpoCommon" value="1" checked />企業共通</label>
			<label for="blnGyoutaiCommon"><input type="checkbox" id="blnGyoutaiCommon"  value="1" checked />業態共通</label>
			<label for="blnTenpoOnly"><input type="checkbox" id="blnTenpoOnly"      value="1" checked />店舗個別</label>
		</td>
	</tr>
	<%If apintWkComType <> CON_TENPO Then%>
		<tr>
			<td class="cell_header" nowrap>
				業態名
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idGyotaiSelector" class="sel_100per" name="idGyotaiSelector">
				</select>
				<input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="idGyotaiSelect_Name" value="">
			</td>
		</tr>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idTenpoSelector" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idTenpoSelector_IdGyotaiSelect" value="idGyotaiSelector">
				<input type="hidden" id="idTenpoSelect_Name" value="">
				<input type="hidden" id="idTenpoSelect_Num" value="">
			</td>
		</tr>
	<%Else%>
		<input type="hidden" id="idGyotaiSelector"  value="<%= apidGyotaiSelector %>">
		<input type="hidden" id="idGyotaiSelect_Name" value="">
		<input type="hidden" id="idTenpoSelector" name="selKigyoList" value="<%= aplngLogonTempoCd %>">
		<input type="hidden" id="idTenpoSelect_Name" value="">
		<input type="hidden" id="idTenpoSelect_Num" value="0">
	<%End If%>
	<tr>
		<td class="cell_header">
			パターン名称
		</td>
		<td class="cell_field" colspan="3">
			<div id="idPatternNameText" class="left" style="width: 160px">
				<input type="text" id="strPatternName" value="" style="width:150px;" maxlength = "30" />
			</div>
			<div class="left">
				<label for="intPatternNameMethod_<%=P_CON_PATTERNNAME_AIMAI%>">
					<input type="radio" name="intPatternNameMethod"	 id="intPatternNameMethod_<%=P_CON_PATTERNNAME_AIMAI%>"
					 value="<%=P_CON_PATTERNNAME_AIMAI%>"	 <% = cfCompareToChecked(apintPatternNameMethod, P_CON_PATTERNNAME_AIMAI) %>
					 />部分一致
				</label>
				<label for="intPatternNameMethod_<%=P_CON_PATTERNNAME_ALLITTI%>">
					<input type="radio" name="intPatternNameMethod"	 id="intPatternNameMethod_<%=P_CON_PATTERNNAME_ALLITTI%>"
					 value="<%=P_CON_PATTERNNAME_ALLITTI%>" <% = cfCompareToChecked(apintPatternNameMethod, P_CON_PATTERNNAME_ALLITTI) %>
					 />完全一致
				</label>
				<label for="intPatternNameMethod_<%=P_CON_PATTERNNAME_ZENPOITTI%>">
					<input type="radio" name="intPatternNameMethod"	 id="intPatternNameMethod_<%=P_CON_PATTERNNAME_ZENPOITTI%>"
					 value="<%=P_CON_PATTERNNAME_ZENPOITTI%>"	 <% = cfCompareToChecked(apintPatternNameMethod, P_CON_PATTERNNAME_ZENPOITTI) %>
					 />前方一致
				</label>
				<label for="intPatternNameMethod_<%=P_CON_PATTERNNAME_KOUHOITTI%>">
					<input type="radio" name="intPatternNameMethod"	 id="intPatternNameMethod_<%=P_CON_PATTERNNAME_KOUHOITTI%>"
					 value="<%=P_CON_PATTERNNAME_KOUHOITTI%>"	 <% = cfCompareToChecked(apintPatternNameMethod, P_CON_PATTERNNAME_KOUHOITTI) %>
					 />後方一致
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示制御
		</td>
		<td class="cell_field" colspan="3">
			<div class="left">
				<label for="intHyojiSeigyoMethod_<%=P_CON_HYOJISEIGYO_HYOJI%>">
					<input type="radio" name="intHyojiSeigyoMethod"	 id="intHyojiSeigyoMethod_<%=P_CON_HYOJISEIGYO_HYOJI%>"
					 value="<%=P_CON_HYOJISEIGYO_HYOJI%>" checked
					 />表示する
				</label>
				<label for="intHyojiSeigyoMethod_<%=P_CON_HYOJISEIGYO_HYOJI_NONE%>">
					<input type="radio" name="intHyojiSeigyoMethod"	 id="intHyojiSeigyoMethod_<%=P_CON_HYOJISEIGYO_HYOJI_NONE%>"
					 value="<%=P_CON_HYOJISEIGYO_HYOJI_NONE%>" 
					 />表示しない
				</label>
				<label for="intHyojiSeigyoMethod_<%=P_CON_HYOJISEIGYO_ALL%>">
					<input type="radio" name="intHyojiSeigyoMethod"	 id="intHyojiSeigyoMethod_<%=P_CON_HYOJISEIGYO_ALL%>"
					 value="<%=P_CON_HYOJISEIGYO_ALL%>"
					 />全て
				</label>
			</div>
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
Call csCreateTenpoSearchLayerHtml_Param(True)

'研修完了項目説明レイヤー
If cfUseDescrioption("tmff10Hyojijun") Then %>
<div id="divDescription_tmff10Hyojijun_1" class="PopupWrapper divLayerBase" style="width:400px;height:130px;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div class="divTitleBox3">表示順</div>

    <table class="common_search_tbl_margin" style="width:400px;height:100px">
	    <tr>
	    	<td  class="cell_header cell_left" style="height:30px">
	       	    <font color="white">表示順について</font>
	    	</td>
        </tr>
        <tr>
            <td align="left" class="cell_field cell_left" style="height:70px">
         		各シフトの入力画面にて、従業員の表示順をｼﾌﾄﾊﾟﾀｰﾝとした場合、
	        	<br>
	        	・各ﾊﾟﾀｰﾝで設定の表示順にて並び替え表示されます。
			</td>
		</tr>
	</table>
</div>
<% End If 

'新規登録レイヤー%>
<div id="idInsertLayer" class="PopupWrapper divLayerBase"  style="width:600px;">
    <table  style="width:100%;">
      <tr><td style="width:30px;">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div></td>
	  <td style="width:300px;">
		<div class="divTitleBox3">ﾊﾟﾀｰﾝ設定</div></td>
	  <td style="width:270px;">
	    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser"></td></tr>
	</table>
	<div id="idMessageBlock_Insert" class="nodisp" style="width:100%; padding: 10px 20px;">
		<div id="spanMessage_Insert" class="forMessage" style="text-align:center;"></div>
	</div>
	<div id="idInsertLayerMeisai">
	</div>
</div>
<%
End Sub
%>
