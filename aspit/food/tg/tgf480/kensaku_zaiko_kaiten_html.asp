<!-- kensaku_zaiko_kaiten_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 「在庫回転期間」明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xIdx
	If Request("hidSenniFlg") = "1" Then
		apdateKijun = Request("hidKijunDate")
		apdateTargetDateFrom = Request("hidTargetDateFrom")
		apdateTargetDateTo = Request("hidTargetDateTo")
	End If
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="150px">
        <col width="250px">
        <col width="150px">
        <col width="250px">
    </colgroup>
    <tr>
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %> 
	    <td class="cell_header_search KigyoSearchAreaOpener">
		    <% cwStr(cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業（R）", "企業（E）"))  %>
		    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
		    <input type="hidden" class="LayerTop" value="" />
		    <input type="hidden" class="LayerLeft" value="350" />	   
	    </td>
	    <td class="cell_field" style="padding: 3px;" colspan="3">

		    <select id="idKigyoSelector" name="selKigyo" class="sel_100per" onchange="asChangeZaikoControl(this);">
		    </select>
		    <input type="hidden" id="idKigyoSelector_InitValue"    value="<% cwStr(0) %>">
		    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="0">
		    <input type="hidden" id="idKigyoSelector_DataFilterKubun" value="2">
	    </td>

    <% Else %>
    <input type="hidden" id="idKigyoSelector" value="<% cwStr(aplngLogonKigyoCd) %>" />
    <% End If %>
    </tr>
    <tr>
		<%If apstrWkComType <> CON_TENPO Then %>
		<td class="cell_header_search TenpoSearchAreaOpener">
			基準店舗
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
		    <input type="hidden" class="LayerTop" value="" />
		    <input type="hidden" class="LayerLeft" value="350" />			
		</td>
		<td class="cell_field ">
			<select id="idTenpoSelector" name="selTenpo" style="width:220px;">
			</select>
		    <input type="hidden" id="idTenpoSelector_InitValue"         value="<%  cwStr(Request("hidKijunTenpo")) %>">
		    <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
		    <input type="hidden" id="idTenpoSelector_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">		
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
		<%Else %>
		<td class="cell_header">
			基準店舗		
		</td>
		<td class="cell_field ">
			<label id="lblTenpoName" name="lblTenpoName" style="width:220px;"><% cwStr(Session("wk_BrcName")) %>
			</label>
			<input type="hidden" id="idTenpoSelector" name="selTenpo" value="<% cwStr(apintLogonTenpoCdIdx) %>"/>
		</td>		
		<% End If %>
		<td class="cell_header_search BumonSearchAreaOpener">
			基準部門
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idBumonSelector" />
		    <input type="hidden" class="Id_TenpoSelect" value="idTenpoSelector" />
		    <input type="hidden" class="LayerTop" value="" />
		    <input type="hidden" class="LayerLeft" value="350" />					
		</td>
		<td class="cell_field ">
			<select id="idBumonSelector" name="selBumon" style="width:220px;">
			</select>		
		    <input type="hidden" id="idBumonSelector_InitValue"     value="<%  cwStr(Request("hidKijunBumon")) %>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1", 2, 0) %>">
			<input type="hidden" id="idBumonSelector_NoSelectLabelType"	value="<% = G_CON_NOSELECT_LABEL_TYPE_BLANK %>">
			<input type="hidden" id="idBumonSelector_EnableNoConfig"  value="<% cwStr(cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1)) %>">
		    <input type="hidden" id="idBumonSelector_OneDataAutoSelected"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">
		    <input type="hidden" id="idBumonSelector_IdTenpoSelect"  value="idTenpoSelector">
		    <input type="hidden" id="idBumonSelector_BumonKitenDate" value="<% cwStr(apstrZaikoKanriKikanFrom) %>">
		</td>  
    </tr>
    <tr>
		<td class="cell_header">
			表示対象店舗部門
		</td>
		<td class="cell_field" colspan="3">
			<div style="float:left;margin-right:5px;">
				<div class="TenpoBumonSearchAreaOpener">
					<input type="button" value="追加"  style="width:60px;margin-top:5px;"/>
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="250" />
					
				</div>
				<input type="button" value="削除" onclick="asDeleteTenpo()" style="width:60px;margin-top:5px;"/>
			</div>
			<div style="float:left;">
			<select id="idTenpoBumonSelector" size="4" style="width:250px;" multiple>
			</select>
			<input type="hidden" id="idTenpoBumonSelector_IdKigyoSelect"  value="idKigyoSelector">
			<label>
				<input type="checkbox" id="chkSaveKanrenTenpoBumon" value="1"/>基準店舗部門の関連店舗部門として保存
			</label>
			</div>
		</td>  
    </tr>
    <tr>
        <td class="cell_header" >
            基準日
        </td>
		<td class="cell_field" colspan="3">
            <% If apstrComType = CON_ASPIT Then %>
	        <input type="text"  id="dateKijun_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
	            maxlength="4"  value="<%=cfYear(apdateKijun) %>">年
            <% Else %>		
            <select id="dateKijun_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateKijun), null) %>
            </select>年
            <% End If %>
            <select id="dateKijun_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKijun), null) %>
            </select>月
            <select id="dateKijun_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateKijun), null) %>
            </select>日
            <span id="dateKijun_W">　</span>
            <img name="imgKijunDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />	
		</td>
    </tr>        
    <tr>
        <td class="cell_header" rowspan="2">
            対象期間
        </td>
        <td class="cell_field" colspan="3">
			<label for="rdoDateMode_<% cwStr(P_CON_KIKAN_RANGE) %>">
			<input type="radio" value="<% cwStr(P_CON_KIKAN_RANGE) %>" name="rdoDateMode" id="rdoDateMode_<% cwStr(P_CON_KIKAN_RANGE) %>" checked />日範囲指定
			</label>
			<label for="rdoDateMode_<% cwStr(P_CON_KIKAN_SINGLE_DATE) %>">
			<input type="radio" value="<% cwStr(P_CON_KIKAN_SINGLE_DATE) %>" name="rdoDateMode" id="rdoDateMode_<% cwStr(P_CON_KIKAN_SINGLE_DATE) %>"  />単日指定
			</label>
			<label for="rdoDateMode_<% cwStr(P_CON_KIKAN_SINGLE_MONTH) %>">
			<input type="radio" value="<% cwStr(P_CON_KIKAN_SINGLE_MONTH) %>" name="rdoDateMode" id="rdoDateMode_<% cwStr(P_CON_KIKAN_SINGLE_MONTH) %>" />単月指定
			</label>		
        </td>
    </tr>
    <tr>
		<td class="cell_field" colspan="3">
			<div id="divYearFrom"  style="float:left;" >
	            <% If apstrComType = CON_ASPIT Then %>
    	        <input type="text"  id="dateTargetDateFrom_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
    	            maxlength="4"  value="<%=cfYear(apdateTargetDateFrom) %>">年
	            <% Else %>				
				<select id="dateTargetDateFrom_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDateFrom), null) %>
				</select>年
				<% End If %>
			</div>
			<div id="divDate" style="float:left;">
				<select id="dateTargetDateFrom_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDateFrom), null) %>
				</select><label id="lblDateMode">月</label>
			</div>
			<div id="divDateFrom" style="float:left;">
				<select id="dateTargetDateFrom_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDateFrom), null) %>
				</select>日
				<span id="dateTargetDateFrom_W">　</span>
				<img name="imgTargetDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			</div>
			<div id="divDateTo" style="float:left;">
            　～　
            <% If apstrComType = CON_ASPIT Then %>
	        <input type="text"  id="dateTargetDateTo_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
	            maxlength="4"  value="<%=cfYear(apdateTargetDateTo) %>">年
            <% Else %>
			<select id="dateTargetDateTo_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDateTo), NULL) %>
			</select>年
			<% End If %>
			<select id="dateTargetDateTo_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDateTo), NULL) %>
			</select>月
			<select id="dateTargetDateTo_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDateTo), NULL) %>
			</select>日
			<span id="dateTargetDateTo_W">　</span>
			<img name="imgTargetDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />			
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan = "4">
			食材抽出条件
		</td>
	</tr>
	<tr>
		<td class="cell_header_search DaiChuBunruiSearchAreaOpener">
			食材分類【中分類】
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idDaiChuBunruiSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />		
        </td>
        <td class="cell_field" colspan="3">
		    <select id="idDaiChuBunruiSelector" name="idDaiChuBunruiSelector" class="sel_100per" size="4" multiple="multiple" >
		    </select>
			<input type="hidden" id="idDaiChuBunruiSelector_InitValue"    value="<% cwStr(0) %>">
			<input type="hidden" id="idDaiChuBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idDaiChuBunruiSelector_IdKigyoSelect" value="idKigyoSelector">	        
        </td>

	</tr>
    <tr>
        <td class="cell_header">
            半製品区分
        </td>
        <td class="cell_field" colspan="3">
		    <label for="rdoHanSeihinKubun_<% cwStr(P_CON_HANSEIHIN_KBN_ALL) %>" id="lblHanSeihinKbn_<% cwStr(P_CON_HANSEIHIN_KBN_ALL) %>">
		    <input type="radio" value="<% cwStr(P_CON_HANSEIHIN_KBN_ALL) %>" name="rdoHanSeihinKubun" id="rdoHanSeihinKubun_<% cwStr(P_CON_HANSEIHIN_KBN_ALL) %>" checked>全て
		    </label>
		    <label for="rdoHanSeihinKubun_<% cwStr(P_CON_HANSEIHIN_KBN_SHOKUZAI) %>" id="lblHanSeihinKbn_<% cwStr(P_CON_HANSEIHIN_KBN_SHOKUZAI) %>">
		    <input type="radio" value="<% cwStr(P_CON_HANSEIHIN_KBN_SHOKUZAI) %>" name="rdoHanSeihinKubun" id="rdoHanSeihinKubun_<% cwStr(P_CON_HANSEIHIN_KBN_SHOKUZAI) %>" >食材のみ
		    </label>
		    <label for="rdoHanSeihinKubun_<% cwStr(P_CON_HANSEIHIN_KBN_HANSEIHIN) %>" id="lblHanSeihinKbn_<% cwStr(P_CON_HANSEIHIN_KBN_HANSEIHIN) %>">
		    <input type="radio" value="<% cwStr(P_CON_HANSEIHIN_KBN_HANSEIHIN) %>" name="rdoHanSeihinKubun" id="rdoHanSeihinKubun_<% cwStr(P_CON_HANSEIHIN_KBN_HANSEIHIN) %>" >半製品のみ
		    </label>			
        </td>
    </tr>
    <tr>
        <td class="cell_header">
			食材コード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idShokuzaiCodeText" class="left ">
                <input type="text" id="strShokuzaiCodeFrom" class="txtAlphabet" maxlength="13"
                 value="<% cwStr(apstrShokuzaiCodeFrom) %>" />
            </div>
            <div id="idShokuzaiCodeTextArea" class="left nodisp">
                <textarea id="strShokuzaiCode" rows="4" cols="13"><% cwStr(apstrShokuzaiCode) %></textarea>
                <input type="hidden" id="strShokuzaiCodeTemp" />
            </div>
            <div id="idShokuzaiCodeTextTo" class="left">
                　～　
                <input type="text" id="strShokuzaiCodeTo" class="txtAlphabet" maxlength="13"
                 value="<% cwStr(apstrShokuzaiCodeTo) %>" disabled />
            </div>
            <div class="left">
                <label for="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="intShokuzaiCodeShiteiMethod"
                     id="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
                     />値指定
                </label>
                <label for="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="intShokuzaiCodeShiteiMethod"
                     id="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
                     />複数指定
                </label>
                <label for="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="intShokuzaiCodeShiteiMethod"
                     id="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
                     />前方一致
                </label>
                <label for="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="intShokuzaiCodeShiteiMethod"
                     id="intShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% = cfCompareToChecked(apintShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
			食材名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strShokuzaiName" class="txtName" maxlength="50"
             value="<% cwStr(apstrShokuzaiName) %>" />
            ＊
        </td>
    </tr>
	<tr>
		<td class="cell_header cell_center" colspan = "4">
			表示条件
		</td>
	</tr>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field" colspan="3">
            <select id="intDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示桁数
        </td>
        <td class="cell_field" colspan="3">
			<label for="chkKetaFlg" >
			<input type="checkbox" id="chkKetaFlg" name="chkKetaFlg" value="1"/>数量の小数点以下を四捨五入
			</label>
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <input type="hidden" id="hidShoriMode" value="<% cwStr(P_CON_SHORI_MODE_ZAIKOKAITEN) %>"/>
    <input type="hidden" id="hidSelTenpoName" value="<% cwStr(Request("hidKijunTenpoName")) %>"/>
    <input type="hidden" id="hidSelBumonName" value="<% cwStr(Request("hidKijunBumonName")) %>" />
    <input type="hidden" id="hidKijunTenpo" value="<% cwStr(Request("hidKijunTenpo")) %>"/>
    <input type="hidden" id="hidKijunBumon" value="<% cwStr(Request("hidKijunBumon")) %>"/>
    <input type="hidden" id="hidKijunDate" value="<% cwStr(Request("hidKijunDate")) %>"/>
    <input type="hidden" id="hidTargetDateKbn" value="<% cwStr(Request("hidTargetDateKbn")) %>"/>
	<input type="hidden" id="hidTargetDateFrom" value="<% cwStr(Request("hidTargetDateFrom")) %>"/>
    <input type="hidden" id="hidTargetDateTo" value="<% cwStr(Request("hidTargetDateTo")) %>"/>    
    <input type="hidden" id="hidZaikoKanriKikanFrom" value="<% cwStr(apstrZaikoKanriKikanFrom) %>"/>
    <input type="hidden" id="hidZaikoKanriKikanTo" value="<% cwStr(apstrZaikoKanriKikanTo) %>"/>
	<input type="hidden" id="hidSenniFlg" name="hidSenniFlg" value="<% cwStr(Request("hidSenniFlg")) %>">
	<input type="hidden" id="hidZaikoShimeNengetsu" value="<% cwStr(apstrShimeNengetsu) %>" />
	<input type="hidden" id="hidKeihiKamokuKbn" value="<% cwStr(apintKeihiKamokuKbn) %>" />
	<input type="hidden" id="hidKessanDay" name="hidKessanDay" value="<% cwStr(apintKessanDay) %>">
	<%
	For xIdx = 0 To apintZaikoControlCnt - 1
	%>
		<input type="hidden" id="hidZaikoShime_<% cwStr(aparrZaikoControlTbl(4,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(0,xIdx)) %>"/>
		<input type="hidden" id="hidTanaoroshiJisshiKbn_<% cwStr(aparrZaikoControlTbl(4,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(1,xIdx)) %>"/>
		<input type="hidden" id="hidKessanDay_<% cwStr(aparrZaikoControlTbl(4,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(5,xIdx)) %>"/>
		<input type="hidden" id="hidZaikoKaitenKikanFrom_<% cwStr(aparrZaikoControlTbl(4,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(9,xIdx)) %>"/>
		<input type="hidden" id="hidZaikoKaitenKikanTo_<% cwStr(aparrZaikoControlTbl(4,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(10,xIdx)) %>"/>
	<%
	Next
	%>	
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
' ダウンロード用フォーム
'--------------------------------------------------
%>
<form name="frmDownload" id="frmDownload" action="../tgf480/download_zaiko_kaiten.asp" method="POST" target="_self" onsubmit="return false">
</form>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
	'企業検索レイヤー用
	Call csCreateKigyoSearchLayerHtml_Param(False)
End If
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'部門検索レイヤー用
Call csCreateBumonSearchLayerHtml_Param(False)
'店舗部門検索レイヤー用
Call asCreateTenpoBumonSearchLayerHtml_Param(False)
'食材分類【中分類】レイヤー用
Call csCreateDaiChuBunruiSearchLayerHtml_Param(False)
End Sub
%>
