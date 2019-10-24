<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************

%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:750px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="15%">
		<col width="*">
	</colgroup>

	<!--仕入日 -->
    <tr>
		<td class="cell_header" rowspan="2">
			<% =apstrRabel %>
		</td>
		<td class="cell_field"  colspan ="3">
            <input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKAN_SINGLE %>"  
                value="<%=P_CON_KIKAN_SINGLE %>" <% = cfCompareToChecked(apintKikan, P_CON_KIKAN_SINGLE) %> >
            <label for="rdoKikan_<%=P_CON_KIKAN_SINGLE %>">単日指定</label>
            <input type="radio" name="rdoKikan" id="rdoKikan_<%=P_CON_KIKAN_RANGE %>" 
                value="<%=P_CON_KIKAN_RANGE %>" <% = cfCompareToChecked(apintKikan, P_CON_KIKAN_RANGE) %>>
            <label for="rdoKikan_<%=P_CON_KIKAN_RANGE %>" >範囲指定</label>
		</td>
	</tr>
    <tr>
	    <td class="cell_field" colspan="3">
		    <!--仕入日(From) -->
			<div id="idKikanArea_F" class="left">
	            <% If apstrComType = CON_ASPIT Then %>
	    	        <input type="text"  id="dateShiteiDateFrom_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
	    	            maxlength="4"  value="<%=cfYear(apstrShiteiDateFrom) %>">年
	            <% Else %>
			        <select id="dateShiteiDateFrom_Y" aspitdate="true">
				        <% Call csMakeNumberList(P_CON_MIN_YEAR_FROM, P_CON_MAX_YEAR, 4, cfYear(apstrShiteiDateFrom), NULL) %>
			        </select>年
		        <% End If %>
			        <select id="dateShiteiDateFrom_M" aspitdate="true">
				        <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrShiteiDateFrom), NULL) %>
			        </select>月
			        <select id="dateShiteiDateFrom_D" aspitdate="true">
				        <% Call csMakeNumberList(1, 31, 2, cfDay(apstrShiteiDateFrom), NULL) %>
			        </select>日
			        <span id="dateShiteiDateFrom_W">　</span>
			        <img name="imgShiteiDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　          ～&nbsp;&nbsp;
            </div> 
		<!--仕入日(To) -->
		    <div id="idKikanArea_T" class="left">
		        <% If apstrComType = CON_ASPIT Then %>
	    	        <input type="text"  id="dateShiteiDateTo_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
	    	            maxlength="4"  value="<%=cfYear(apstrShiteiDateTo) %>">年
	            <% Else %>
			        <select id="dateShiteiDateTo_Y" aspitdate="true">
				        <% Call csMakeNumberList(P_CON_MIN_YEAR_TO, P_CON_MAX_YEAR, 4, cfYear(apstrShiteiDateTo), NULL) %>
			        </select>年
		        <% End If %>
			        <select id="dateShiteiDateTo_M" aspitdate="true">
				        <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrShiteiDateTo), NULL) %>
			        </select>月
			        <select id="dateShiteiDateTo_D" aspitdate="true">
				        <% Call csMakeNumberList(1, 31, 2, cfDay(apstrShiteiDateTo), NULL) %>
			        </select>日
			        <span id="dateShiteiDateTo_W">　</span>
			        <img src="<%= G_CON_IMG_CALENDER%>" name="imgShiteiDateTo_Calender" id = "imgCalendarOn" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			        <img src="<%=G_CON_IMG_CALENDER_DIS %>" id="imgCalendarOff" valign="middle" class="imgCalender nodisp"  />
	        </div>
	    </td>
	</tr>
	<!-- 集計単位 -->
	<%If apblnShukeiFlg = 1 Then %>	
	    <tr>
		    <td class="cell_header" nowrap>
			    集計単位
		    </td>
		    <td class="cell_field" colspan = "3" nowrap>
	    	    <input type="radio" name="rdoShukei" id="rdoShukei_<%=P_CON_SHUKEI_DAIBUNRUI%>" 
	    	        value="<%=P_CON_SHUKEI_DAIBUNRUI%>" <% = cfCompareToChecked(apintShukeiTani, P_CON_SHUKEI_DAIBUNRUI) %>>
			    <label for="rdoShukei_<%=P_CON_SHUKEI_DAIBUNRUI%>">大分類</label>&nbsp;
    			
			    <input type="radio" name="rdoShukei" id="rdoShukei_<%=P_CON_SHUKEI_SHUKEIBUNRUI%>" 
			        value="<%=P_CON_SHUKEI_SHUKEIBUNRUI%>" <% = cfCompareToChecked(apintShukeiTani, P_CON_SHUKEI_SHUKEIBUNRUI) %>>
			    <label for="rdoShukei_<%=P_CON_SHUKEI_SHUKEIBUNRUI%>">集計分類</label>&nbsp;
		    </td>
	    </tr>
	<%End If%>
	<!-- 出力単位 -->
	<%If apstrWkComType <> CON_TENPO Then %>	
	<tr>
		<td class="cell_header" nowrap>
			出力単位
		</td>
		<td class="cell_field" colspan = "3" nowrap>
	    	<input type="radio" name="rdoShutsuryoku" id="rdoShutsuryoku_<%=P_CON_SORT_CHIKU%>" 
	    	    value="<%=P_CON_SORT_CHIKU%>" <% = cfCompareToChecked(apintShutsuryokuTani, P_CON_SORT_CHIKU) %>>
			<label for="rdoShutsuryoku_<%=P_CON_SORT_CHIKU%>">地区別</label>&nbsp;
			
			<input type="radio" name="rdoShutsuryoku" id="rdoShutsuryoku_<%=P_CON_SORT_GYOTAI%>" 
			    value="<%=P_CON_SORT_GYOTAI%>" <% = cfCompareToChecked(apintShutsuryokuTani, P_CON_SORT_GYOTAI) %>>
			<label for="rdoShutsuryoku_<%=P_CON_SORT_GYOTAI%>">業態別</label>&nbsp;
		</td>
	</tr>
	<%End If%>
	<%If apstrWkComType <> CON_TENPO Then%>
	    <tr>
		    <td class="cell_header" nowrap>
			    明細単位
		    </td>
		    <td class="cell_field" colspan = "3" nowrap>
	    	    <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_TENPO%>" 
	    	        value="<%=P_CON_MEISAI_TENPO%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_TENPO) %>>
			    <label for="rdoMeisai_<%=P_CON_MEISAI_TENPO%>">店舗</label>&nbsp;
    			<%If apblnBumonFlg = True Then %>
			        <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_BUMON%>" 
			            value="<%=P_CON_MEISAI_BUMON%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_BUMON) %>>
			        <label for="rdoMeisai_<%=P_CON_MEISAI_BUMON%>">部門</label>&nbsp;
        			
	    	        <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_TENPOANDBUMON%>" 
	    	            value="<%=P_CON_MEISAI_TENPOANDBUMON%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_TENPOANDBUMON) %>>
			        <label for="rdoMeisai_<%=P_CON_MEISAI_TENPOANDBUMON%>">店舗/部門</label>&nbsp;
    			<%End If %>
			    <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_NOTHING%>" 
			        value="<%=P_CON_MEISAI_NOTHING%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_NOTHING) %>>
			    <label for="rdoMeisai_<%=P_CON_MEISAI_NOTHING%>">無</label>&nbsp;
		    </td>
	    </tr>
	<%ElseIf apblnBumonFlg = 1 Then %>
	    <tr>
		    <td class="cell_header" nowrap>
			    明細単位
		    </td>
		    <td class="cell_field" colspan = "3" nowrap>
	            <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_TENPO%>"
	                value="<%=P_CON_MEISAI_TENPO%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_TENPO) %>>
	            <label for="rdoMeisai_<%=P_CON_MEISAI_TENPO%>">店舗</label>&nbsp;

	            <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_BUMON%>" 
	                value="<%=P_CON_MEISAI_BUMON%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_BUMON) %>>
	            <label for="rdoMeisai_<%=P_CON_MEISAI_BUMON%>">部門</label>&nbsp;
    			
	            <input type="radio" name="rdoMeisai" id="rdoMeisai_<%=P_CON_MEISAI_TENPOANDBUMON%>"
	                value="<%=P_CON_MEISAI_TENPOANDBUMON%>" <% = cfCompareToChecked(apintMeisai, P_CON_MEISAI_TENPOANDBUMON) %>>
	            <label for="rdoMeisai_<%=P_CON_MEISAI_TENPOANDBUMON%>">店舗/部門</label>&nbsp;
		    </td>
	    </tr>
	<%End If %>
	<%If apstrWkComType <> CON_TENPO Then %>
	    <!--地区、業態計-->
	    <tr>
		    <td class="cell_header" nowrap>
			    <label id = "idChiku">地区計 </label>
		    </td>		    
		    <td class="cell_field" colspan = "0" nowrap>
	    	    <input type="radio" name="rdoChiku" id="rdoChiku_<%=P_CON_CHIKU_ON%>" 
	    	        value="<%=P_CON_CHIKU_ON%>" <% = cfCompareToChecked(apintChiku, P_CON_CHIKU_ON) %>>
			    <label for="rdoChiku_<%=P_CON_CHIKU_ON%>">有</label>&nbsp;
    			
			    <input type="radio" name="rdoChiku" id="rdoChiku_<%=P_CON_CHIKU_OFF%>" 
			        value="<%=P_CON_CHIKU_OFF%>" <% = cfCompareToChecked(apintChiku, P_CON_CHIKU_OFF) %>>
			    <label for="rdoChiku_<%=P_CON_CHIKU_OFF%>">無</label>&nbsp;
		    </td>
		    <td class="cell_header" nowrap>
			    総合計
		    </td>
		    <td class="cell_field" colspan = "2" nowrap>
	    	    <input type="radio" name="rdoGoukei" id="rdoGoukei_<%=P_CON_SUM_ON%>" 
	    	        value="<%=P_CON_SUM_ON%>" <% = cfCompareToChecked(apintGoukei, P_CON_SUM_ON) %>>
			    <label for="rdoGoukei_<%=P_CON_SUM_ON%>">有</label>&nbsp;
    			
			    <input type="radio" name="rdoGoukei" id="rdoGoukei_<%=P_CON_SUM_OFF%>" 
			        value="<%=P_CON_SUM_OFF%>" <% = cfCompareToChecked(apintGoukei, P_CON_SUM_OFF) %>>
			    <label for="rdoGoukei_<%=P_CON_SUM_OFF%>">無</label>&nbsp;
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header" nowrap>
			    科目集計(構成比)
		    </td>
		    <td class="cell_field" colspan = "3" nowrap>
	    	    <input type="radio" name="rdoKamoku" id="rdoKamoku_<%=P_CON_KAMOKUANDRATE_ON%>" 
	    	        value="<%=P_CON_KAMOKUANDRATE_ON%>" <% = cfCompareToChecked(apintKamoku, P_CON_KAMOKUANDRATE_ON) %>>
			    <label for="rdoKamoku_<%=P_CON_KAMOKUANDRATE_ON%>">有(科目構成比)</label>&nbsp;
    			
			    <input type="radio" name="rdoKamoku" id="rdoKamoku_<%=P_CON_KAMOKU_ON%>" 
			        value="<%=P_CON_KAMOKU_ON%>" <% = cfCompareToChecked(apintKamoku, P_CON_KAMOKU_ON) %>>
			    <label for="rdoKamoku_<%=P_CON_KAMOKU_ON%>">有</label>&nbsp;
    			
			    <input type="radio" name="rdoKamoku" id="rdoKamoku_<%=P_CON_KAMOKU_OFF %>" 
			        value="<%=P_CON_KAMOKU_OFF%>" <% = cfCompareToChecked(apintKamoku, P_CON_KAMOKU_OFF) %>>
			    <label for="rdoKamoku_<%=P_CON_KAMOKU_OFF%>">無</label>&nbsp;
		    </td>
	    </tr>
	<%End If%>
	<%If apintFcMode = G_CON_FC_MODE_SER Or apintFcMode = G_CON_FC_MODE_SEE Then %>
	    <tr>
	    	<%If apintFcMode = G_CON_FC_MODE_SER Then %>
    		    <td class="cell_header" nowrap>
	    		    企業名（E）
		        </td>
		    <%ElseIf apintFcMode = G_CON_FC_MODE_SEE Then%>
    		    <td class="cell_header" nowrap>
	    		    企業名（R）
		        </td>		    
		    <%End If%>
		    <td class="cell_field" colspan = "3">
			    <select id="idKigyoSelector" name="selKigyo" class="sel_MeisaiTenpo">
			    </select>
	            <input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
	            <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect" value="1">
                <input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"     value="<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>">
		    </td>
	    </tr>
	<%Else %>
	    <input type="hidden" id= "idKigyoSelector" name="selKigyo" value="<% = aplngLogonKigyoCd %>">
	
	<%End If %>
	<%If apstrWkComType <> CON_TENPO Then%>
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener">
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop"  value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field" style="padding: 3px;" colspan="3">
			    <select id="idTenpoSelector" name = "selTenpo" style = "width:250px;" size="5" multiple >
			    </select>
        	    <input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect" value ="idKigyoSelector"/>
			    <input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
		    </td>
	    </tr>
	<%Else%>
			<input type="hidden" id="idTenpoSelector" name = "selTenpo" value="<% = aplngLogonTenpoCd%>">
	<%End If%>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>

	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="hidCommon_Mode"   value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="hidLogonKigyoCd"  value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="hidLogonUserId"   value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="hidTenpoKbn"      value="<%= apintTenpoKbn %>" />

	<input type="hidden" id="idSelect_Common_ShukeiFlg"    name="Select_Common_ShukeiFlg"    value="<%= apblnShukeiFlg %>" />
	<input type="hidden" id="idSelect_Common_BumonFlg"     name="Select_Common_BumonFlg"     value="<%= apblnBumonFlg %>" />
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
%>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
%>

<%
End Sub
%>
