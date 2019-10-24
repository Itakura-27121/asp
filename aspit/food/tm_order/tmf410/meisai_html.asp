<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'*  更新履歴    : Rev 14.6.6 仕入先別設定レイヤー、部門別設定レイヤーの追加 by原田
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<br>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px; display:none;">
    <form method="POST" name="frmSearch" onsubmit="return false" target="_self">
    
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
	    <td colspan = "2" class = " search_cell_group_header cell_center" nowrap>表示条件</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			表示件数
		</td>
		<td class="cell_left cell_field">
			<select id="sel_MaxCount" name="sel_MaxCount" class="selNum4">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			&nbsp;件
		</td>
	</tr>
	<%If apstrWkComType <> CON_HONBU Then  %>
	    <tr>
	        <td colspan = "2" class = " search_cell_group_header cell_center" nowrap>絞込条件</td>
	    </tr>
	<%End If %>
	</table>
	<%If apstrWkComType = CON_HONBU Then    '本部ログイン時 %>
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		    <tr>
			    <td width="150px" class="cell_header2" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiTanni')">
				    発注分類設定単位
				    </span>
			    </td>
			    <td colspan="3" class="cell_field" nowrap>
				    <input type="radio" name="rdoHacchuBunruiTanni" id="rdoHacchuBunruiTanni_0" class = "HacchuBunruiTanni" value="0" <% = cfCompareToChecked(apintDefaultHBTanni, 0) %> >
				    <label for="rdoHacchuBunruiTanni_0">業態</label>
				    <input type="radio" name="rdoHacchuBunruiTanni" id="rdoHacchuBunruiTanni_1" class = "HacchuBunruiTanni" value="1" <% = cfCompareToChecked(apintDefaultHBTanni, 1) %>>
				    <label for="rdoHacchuBunruiTanni_1">店舗</label>
			    </td>
		    </tr>
		    <tr>
	            <td colspan = "4" class = " search_cell_group_header cell_center" nowrap>絞込条件</td>
	        </tr>
			<tr>
			    <td width="150px" class="cell_header2" nowrap>
			    	業態名
			   	</td>
		   		<td id = "Td_GyotaiSelect" width="250px"  class="cell_field" style="padding: 3px;">
			        <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size = "5" multiple>
			        </select>
			        <input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
			        <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
			        <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
		        </td>
		        <td width="150px" class="Class_TenpoSelect cell_header_search TenpoSearchAreaOpener" nowrap>
					店舗名
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
					<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="350" />
				</td>
				<td width="250px" class="Class_TenpoSelect cell_field" style="padding: 3px;">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size = "5" multiple>
					</select>
					<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
					<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
					<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				</td>
			</tr>	   	
	</table>
	<%End If %>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td rowspan = "2" width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiShiyouKikan')">
			使用期間
			</span>
		</td>
		<td class="cell_field" nowrap>
			<%Call asSet_ShiyouKikan 	'使用期間表示HTML%>
		</td>
	</tr>
	<tr>
		<td class="cell_field" nowrap>
			<input type="checkbox" name="chkUse_End" id="chkUse_End" value="1" <% = cfCompareToChecked(apintUseEnd, 1) %>>
			<label for ="chkUse_End"><span class = "Shiteibi_Lbl"></span>&nbsp; 時点で使用終了</label>
			<input type="checkbox" name="chkUse_Now" id="chkUse_Now" value="1"<% = cfCompareToChecked(apintUseNow, 1) %> >
			<label for ="chkUse_Now"><span class = "Shiteibi_Lbl"></span>&nbsp; 時点で使用中</label>
			<input type="checkbox" name="chkUse_Before" id="chkUse_Before"  value="1" <% = cfCompareToChecked(apintUseBefore, 1) %>>
			<label for ="chkUse_Before"><span class = "Shiteibi_Lbl"></span>&nbsp; 時点で使用開始前</label>
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiGyomuKbn')">
			使用業務区分
			</span>
		</td>
		<td class="cell_field" nowrap>
			<input type="checkbox" name="chkUse_HacchuOnly" id="chkUse_HacchuOnly" value="1" <% = cfCompareToChecked(apintUseHacchuOnly, 1) %>>
			<label for="chkUse_HacchuOnly">発注でのみ使用</label>
			<input type="checkbox" name="chkUse_ZaikoOnly" id="chkUse_ZaikoOnly" value="1" <% = cfCompareToChecked(apintUseZaikoOnly, 1) %> >
			<label for="chkUse_ZaikoOnly">在庫・棚卸で使用</label>
			<input type="checkbox" name="chkUse_ZaikoHacchu" id="chkUse_ZaikoHacchu" value="1" <% = cfCompareToChecked(apintUseZaikoHacchu, 1) %> >
			<label for="chkUse_ZaikoHacchu">両方で使用</label>
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiCD')">
			発注分類コード
			</span>
		</td>
		<td class="cell_field" nowrap>
		    <div style="width:63px;" class="left">
		        <textarea name="txtHacchuBunruiCD" id="idtxtHacchuBunruiCD" style="width:55px; text-align: right; ime-mode: disabled; display: none;" rows = "3"></textarea>
			    <input type="text" name="txtHacchuBunruiCD_F" id="idtxtHacchuBunruiCD_F" class="txtNum7" style="text-align: right;" maxlength="4">
			</div>
			<div style="vertical-align: top;" class="left">
			    &nbsp;～&nbsp;
			    <input type="text" name="txtHacchuBunruiCD_T" id="idtxtHacchuBunruiCD_T" class=" txtNum7" style="text-align: right;" maxlength="4">
			    &nbsp;&nbsp;
			</div>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_0" class="rdo_HB_CDShitei" value="0"  checked>
			<label for="rdoHBShitei_0">値指定</label>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_1" class="rdo_HB_CDShitei" value="1" >
			<label for="rdoHBShitei_1">複数指定</label>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_2" class="rdo_HB_CDShitei" value="2" >
			<label for="rdoHBShitei_2">前方一致</label>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_3" class="rdo_HB_CDShitei" value="3" >
			<label for="rdoHBShitei_3">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiNM')">
			発注分類名称
			</span>
		</td>
		<td class="cell_field" nowrap>
			＊
			<input type="text" name="txtHacchuBunruiNM" id="idtxtHacchuBunruiNM"  style="width: 250px;" maxlength=20">
			＊
		</td>
	</tr>
	</table>
	<br>
	<%'リセットボタン%>
	<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" name="imgReset" class="img_right img_button">
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<!--発注分類CD入力チェック用hideen項目-->
	<input type="hidden" id="hidHBCodeMulti" >
	</form>
	
</div>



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
%>
<%'新規登録レイヤー %>
<div id="idTourokuLayer" class="PopupWrapper LayerFrame" style="width: 600px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
    <div class = "common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div id = "TourokuLayer_Title" class="divTitleBox3">発注分類登録</div>
	</div>
	<!--▼複写登録用フォーム-->
	<form action="default.asp" method="POST" name="frmTouroku" onsubmit="return false" target="_self">
	    <%'セッションチェック用hidden項目%>
	    <%Call csSessionCheck_hiddenHtml()%>
	    <!-- 処理モード -->
	    <input type="hidden" name="hidShoriMode">
	    <!--設定レイヤー・設定有無ﾌﾗｸﾞ-->
	    <div id = "SetteiFlgdiv">
	      <input type="hidden" id="idShiiresakiDisp_ExistFlg" name="ShiiresakiDisp_ExistFlg" >
	      <input type="hidden" id="idBumonDisp_ExistFlg" name="BumonDisp_ExistFlg" >
	      <input type="hidden" id="idOBMaintenance_ExistFlg" name="OBMaintenance_ExistFlg" >  
	    </div>
	    <br>
	    <div id="idTourokuLayerResult" style="margin-top: 10px;">
	    </div>
	    <br>
	    <div id="idTourokuLayerMeisai" style="margin-top: 10px;">
	    </div>
	</form>
</div>

<%'設定用レイヤー %>
<div id="idSetteiLayer" class="PopupWrapper_SetteiLayer LayerFrame" style="width: 850px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right ChangeLayer_Settei">
	<br>
	<div class = "common_search_div_title" width ="80%">
	    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    <div id = "SetteiLayer_Title" class="divTitleBox3" style="float: left;"></div>
	</div>
	<div id="idSetteiLayerDefault" style="margin-top: 10px;">
	</div>
	<div id="idSetteiLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)   '初期表示画面用
Call csCreateTenpoSearchLayerHtml_Param(True)   '登録レイヤ用
Call csCreateTenpo_tmf410_SearchLayerHtml_Param(True)   '設定レイヤ用

End Sub
%>


