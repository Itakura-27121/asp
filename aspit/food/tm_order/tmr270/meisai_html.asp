<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'*              : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<% If apblnConst_DebugMode = True Then %>
【prototype】▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:600px; padding:10px;">
	<table>
	<colgroup>
		<col width="90px" />
		<col width="120px" />
		<col width="100px" />
		<col width="200px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン企業CD</td>
		<td>
			<% = aplngLogonKigyoCd %>
		</td>
	</tr>
	<tr>
		<td>FC区分</td>
		<td>
			<% = afGetFcModeName() %>
		</td>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
	</tr>
	</table>
</div>
<% End If %>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form name="frmJyoken" id="idFrmJyoken">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">	
	<tr>
	    <td colspan="2" class="common_search_cell_header cell_center">
	        出力条件
	    </td>	  
	</tr>
	<tr>	
		<td class="common_search_cell_header">
			仕入先一覧表示件数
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
	
	<tr>
	    <td colspan="2" class="common_search_cell_header cell_center">
	        表示条件
	    </td> 
	</tr>
	<tr>
		<td class="common_search_cell_header">
	        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OB_Foramt')">フォーマット</span>
	    </td>
	    <td class="cell_field" colspan="3">
	        <label for="rdoFormat_<%=P_CON_FORMAT_A4 %>">
		        <input type="radio" name="rdoFormat" id="rdoFormat_<%=P_CON_FORMAT_A4 %>" value="<%=P_CON_FORMAT_A4 %>" 
		        <% = cfCompareToChecked(apintFormat, P_CON_FORMAT_A4) %>>	  
	            A4縦
	        </label>
	        
		    <label for="rdoFormat_<%=P_CON_FORMAT_B4 %>">
		        <input type="radio" name="rdoFormat" id="rdoFormat_<%=P_CON_FORMAT_B4 %>" value="<%=P_CON_FORMAT_B4 %>" 
		        <% = cfCompareToChecked(apintFormat, P_CON_FORMAT_B4) %>>	  
	            B4横
	        </label>
	    </td>
	</tr>
	<tr>
	    <!-- 店舗ログイン、仕入先ログイン時は項目説明を切替 -->
	    <% If apstrComType = CON_TENPO OR apstrComType = CON_SIIRE Then %>	    
	        <td class="common_search_cell_header">
	            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OB_TitleOutPut_None')">タイトル出力</span>
	        </td>
	    <% Else %>
	        <td class="common_search_cell_header">
	            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OB_TitleOutPut')">タイトル出力</span>
	        </td>
	    <% End If %>
	    
	    <td id="tdTitle" class="cell_field" colspan="3">
	        <select id="selTitleList" class="sel_100per">
			    <option value="0" selected>標準タイトル</option>
			    <% call csMakeList(apKigyoList,0,2,null,false,apKigyoCount) %>
			</select>
	    </td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
	        出力順
	    </td>
	    <td class="cell_field" colspan="3">
	        <label for="rdoOutput_<%=P_CON_OUTPUT_SHOKUZAI %>">
		        <input type="radio" name="rdoOutput" id="rdoOutput_<%=P_CON_OUTPUT_SHOKUZAI %>" value="<%=P_CON_OUTPUT_SHOKUZAI %>" 
		        <% = cfCompareToChecked(apintOutput, P_CON_OUTPUT_SHOKUZAI) %>>	  
	            食材別（優先順位・大分類・中分類・食材）
	        </label>
	        
		    <label for="rdoOutput_<%=P_CON_OUTPUT_SIIRE %>">
		        <input type="radio" name="rdoOutput" id="rdoOutput_<%=P_CON_OUTPUT_SIIRE %>" value="<%=P_CON_OUTPUT_SIIRE %>" 
		        <% = cfCompareToChecked(apintOutput, P_CON_OUTPUT_SIIRE) %>>	  
	            仕入先別（優先順位・仕入先・大分類・中分類・食材）
	        </label>
	    </td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
	        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OB_FoodInfo')">食材情報</span>
	    </td>
	    <td class="cell_field" colspan="3">
	        <label for="rdoShokuzai_<%=P_CON_OUTPUT_SHOKUZAI %>">
		        <input type="radio" name="rdoShokuzai" id="rdoShokuzai_<%=P_CON_OUTPUT_SHOKUZAI %>" value="<%=P_CON_OUTPUT_SHOKUZAI %>" 
		        <% = cfCompareToChecked(apintShokuzai, P_CON_OUTPUT_SHOKUZAI) %>>	  
	            食材コード非表示
	        </label>
	        
		    <label for="rdoShokuzai_<%=P_CON_SHOKUZAI_GYOSYA %>">
		        <input type="radio" name="rdoShokuzai" id="rdoShokuzai_<%=P_CON_SHOKUZAI_GYOSYA %>" value="<%=P_CON_SHOKUZAI_GYOSYA %>" 
		        <% = cfCompareToChecked(apintShokuzai, P_CON_SHOKUZAI_GYOSYA) %>>	  
	            業者食材コード表示
	        </label>
	        
	        <label for="rdoShokuzai_<%=P_CON_SHOKUZAI_KIGYO %>">
		        <input type="radio" name="rdoShokuzai" id="rdoShokuzai_<%=P_CON_SHOKUZAI_KIGYO %>" value="<%=P_CON_SHOKUZAI_KIGYO %>" 
		        <% = cfCompareToChecked(apintShokuzai, P_CON_SHOKUZAI_KIGYO) %>>	  
	            企業食材コード表示
	        </label>
	    </td>
	</tr>
	
	<tr>
	    <td colspan="2" class="common_search_cell_header cell_center">
	        絞込条件
	    </td> 
	</tr>
	<!--◆FC・仕入先ログイン時のみ表示 -->
	<% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER OR apstrComType = CON_SIIRE Then %>	        
	<tr>
		<% If apintFcMode = G_CON_FC_MODE_SEE Then %>
		<td class="common_search_cell_header" nowrap>企業名（R)
		<% ElseIf apintFcMode = G_CON_FC_MODE_SER Then %>
		<td class="common_search_cell_header" nowrap>企業名（E)
		<% ElseIf apstrComType = CON_SIIRE Then %> 
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>企業名			
		    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
		    <input type="hidden" class="LayerTop" value="" />
		    <input type="hidden" class="LayerLeft" value="" />
		<% End If %>
		</td>
		<td class="cell_field" colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" colspan="3">
			</select>			
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<%= aphidKigyoCd %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="0">
			<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
			<input type="hidden" id="idKigyoSelector_ValueType" value="0">
		</td>
	</tr>
	<% End If %>
	
	<tr>	
		<td class="common_search_cell_header">
	        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OB_HacchuTanni')">発注分類設定単位</span>
	    </td>
	    <td class="cell_field" colspan="3">
	        <label for="rdoUnit_<%=P_CON_UNIT_GYOTAI %>">
		        <input type="radio" name="rdoUnit" id="rdoUnit_<%=P_CON_UNIT_GYOTAI %>" value="<%=P_CON_UNIT_GYOTAI %>" 
		        <% = cfCompareToChecked(apintUnit, P_CON_UNIT_GYOTAI) %>>	  
	            業態
	        </label>
	        
		    <label for="rdoUnit_<%=P_CON_UNIT_TENPO %>">
		        <input type="radio" name="rdoUnit" id="rdoUnit_<%=P_CON_UNIT_TENPO %>" value="<%=P_CON_UNIT_TENPO %>" 
		        <% = cfCompareToChecked(apintUnit, P_CON_UNIT_TENPO) %>>	  
	            店舗
	        </label>
	    </td>
	</tr>
	<%'■ログインユーザが「店舗」以外の場合 %>
    <% If apstrComType = CON_TENPO Then %>
    <tr name="NmGyotai" style="display:none">
    <% ElseIf apintUnit = P_CON_UNIT_GYOTAI Then %>
    <tr name="NmGyotai">
    <% Else %>
    <tr name="NmGyotai" style="display:none">
    <% End If %>
	    <td class="common_search_cell_header" >
		    業態名			
	    </td>
	    <td class="cell_field" style="padding: 3px;" colspan="3">
		    <select id="idGyotaiSelector" name="selGyotai" class="sel_100per">
		    </select>
		    <input type="hidden" id="idGyotaiSelector_InitValue"          value="<%= aphidGyotaiTenpoCd %>">            
            <input type="hidden" id="idGyotaiSelector_FlagHacchuBunrui"   value="0">
            <input type="hidden" id="idGyotaiSelector_IdKigyoSelect"      value="idKigyoSelector">
            <input type="hidden" id="idGyotaiSelector_FlagKeepSelected"   value="0">            
            <%'■ログインユーザが「SVR」の場合 %>
            <% If apintFcMode = G_CON_FC_MODE_SVR Then %>
                <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>" >
                <input type="hidden" id="idGyotaiSelector_FlagNoSelect" value="0">
            <%'■ログインユーザが「仕入先」以外の場合 %>
            <% ElseIf Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
                <input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector" >
            <%End If %>
	    </td>
    </tr>
    <%'■ログインユーザが「店舗」以外の場合 %>
    <% If apstrComType = CON_TENPO Then %>
    <tr name="NmTenpo" style="display:none">
    <% ElseIf apintUnit = P_CON_UNIT_TENPO Then %>
    <tr name="NmTenpo">
    <% Else %>
    <tr name="NmTenpo" style="display:none">
    <% End If %>
        <% If apstrComType = CON_SIIRE Then %>
            <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki"  nowrap>
        <% Else %>
            <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
        <% End If %>
	        店舗名
	        <img id="idSearch_Glass" src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>	        
	    <td class="cell_field" style="padding: 3px;" name="NmTenpo" colspan="3">		   
	        <select id="idTenpoSelector" name="selTenpo" class="sel_100per">
	        </select>
	        <input type="hidden" id="idTenpoSelector_InitValue" value="<%= aphidGyotaiTenpoCd %>">            
            <input type="hidden" id="idTenpoSelector_FlagTenpoTanka"    value="9">
            <input type="hidden" id="idTenpoSelector_FlagHacchuBunrui"  value="0">
            <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
            <input type="hidden" id="idTenpoSelector_FlagKeepSelected"  value="0">
            <%'■ログインユーザが「SVR」の場合 %>
            <% If apintFcMode = G_CON_FC_MODE_SVR Then %>
                <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
            <% End If %>
            <%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idTenpoSelector_ValueType" value="<%= G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idTenpoSelector_ValueType" value="<%= G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
                <input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector" >
            <%End If %>
	    </td>
    </tr>
    
    <!-- 基準日 -->
	<tr>    
	    <td class="common_search_cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBKijunbi_Hacchu')">基準日</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <div class="left">
        		<!-- 年 -->
	            <%'管理者 %>
	            <% If apstrComType_Sub = CON_ASPIT Then %>
	                <input type="text" id="idRecordYear" name="selRecord" class="txtNum4" onchange="afGetYoubi();" value="<%= Left(cfSetDatetime(),4) %>" maxlength="4" style="text-align:right; ime-mode: disabled; vertical-align:middle;"> 年
		        <% Else %>    
        		
		        <%'管理者以外 %>    
                <select id="idRecordYear" name="selRecord" class="txtNum4" onchange="afGetYoubi();">
                    <% Call csMakeNumberListStep(Year(cfSetDatetime) - 2, Year(cfSetDatetime) + 2, 1, 4, Cstr(Year(cfSetDatetime)), 9999, false) %>
                </select> 年
		        <% End If %>
		        
		        <!--月-->
		        <select id="idRecordMonth" name="selRecord" class="txtNum2" onchange="afGetYoubi();">
		            <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Month(cfSetDatetime), 2), 99, false) %>
		        </select> 月
        		
		        <!--日-->
		        <select id="idRecordDay" name="selRecord" class="txtNum2" onchange="afGetYoubi();">
		            <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Day(cfSetDatetime), 2), 99, false) %>
		        </select> 日
                
                <!--曜日-->
		        <font id="idRecordYoubi"></font>&nbsp;
        		
		        <!-- カレンダー -->
	            <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				        onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', afGetYoubi2, '<%= Year(cfSetDatetime) - 2%>', '<%= Year(cfSetDatetime) + 1%>', 200, 100);">															
		    </div>
		    <input type="button" class="right" value="指定無し" name="btnSearchblank" style="cursor: pointer;" onclick="asClearRecordDate();">	
		</td>
	</tr>
	
	<%'発注分類(業態) %>
	<% IF apintUnit = P_CON_UNIT_GYOTAI Then %>
	<tr id="idHacchuBunrui_Gyotai" name="HacchuGyotai">
	<% Else %>
	<tr id="idHacchuBunrui_Gyotai" name="HacchuGyotai" style="display:none">
    <% End If %>	
		<td class="common_search_cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idHacchuGyotaiSelector" name="selHacchuBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idHacchuGyotaiSelector_InitValue"     value="<% = aphidHacchuCd %>">
			<input type="hidden" id="idHacchuGyotaiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idHacchuGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idHacchuGyotaiSelector_IdGyotaiSelect"value="idGyotaiSelector">
			<input type="hidden" id="idHacchuGyotaiSelector_Year"          value="idRecordYear">
			<input type="hidden" id="idHacchuGyotaiSelector_Month"         value="idRecordMonth">
			<input type="hidden" id="idHacchuGyotaiSelector_Day"           value="idRecordDay">
			<%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idHacchuGyotaiSelector_ValueType" value="<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idHacchuGyotaiSelector_ValueType" value="<% = G_CON_S_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>          
		</td>
	</tr>
	<%'発注分類(店舗) %>
	<% IF apintUnit = P_CON_UNIT_TENPO Then %>
	<tr id="idHacchuBunrui_Tenpo" name="HacchuTenpo">
	<% Else %>
	<tr id="idHacchuBunrui_Tenpo" name="HacchuTenpo" style="display:none">
    <% End If %>	
		<td class="common_search_cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idHacchuTenpoSelector" name="selHacchuBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idHacchuTenpoSelector_InitValue"     value="<% = aphidHacchuCd %>">
			<input type="hidden" id="idHacchuTenpoSelector_FlagNoSelect"  value="1">			
			<input type="hidden" id="idHacchuTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idHacchuTenpoSelector_IdTenpoSelect" value="idTenpoSelector">
			<input type="hidden" id="idHacchuTenpoSelector_Year"          value="idRecordYear">
			<input type="hidden" id="idHacchuTenpoSelector_Month"         value="idRecordMonth">
			<input type="hidden" id="idHacchuTenpoSelector_Day"           value="idRecordDay">
			<%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idHacchuTenpoSelector_ValueType" value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idHacchuTenpoSelector_ValueType" value="<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>            
		</td>
	</tr>	
	<%'◆使用業務表示制御 %>
	<% If apblnGyomuShowFlg = True Then %>
	<tr>
	    <td class="common_search_cell_header">
			<label>使用業務区分</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_OR %>"     id="chkGyomu_<%=P_CON_GYOMU_OR %>"     <%= apstrGyomu_Or %>> <label for="chkGyomu_<%=P_CON_GYOMU_OR %>">在庫・発注で使用</label>
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" id="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" <%= apstrGyomu_Hacchu %>> <label for="chkGyomu_<%=P_CON_GYOMU_HACCHU %>">発注でのみ使用</label>
	        <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  id="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  <%= apstrGyomu_Zaiko %>> <label for="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>">在庫でのみ使用</label>
		</td>
	</tr>
	<% End If %>
	</table>
		
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" style="margin-top:5px">
</form>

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
	
	<input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= apintMstReferType %>">	
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonKigyoCd %>">
	<!--ページ切替関連-->
	<input type="hidden" id="hidPageHoukou" />       <!--ページ方向（Ajax受け渡し) -->
	<input type="hidden" id="hidMaxCount"   />        <!--表示件数（Ajax受け渡し) -->
	
	<%'帳票表示プレビュー用%>	
    <form name="frmPreview" id="frmPreview" action="../tmr270/preview_submit.asp" method="POST" target="_self" onsubmit="return false">
	    <input type="hidden" id="hidV_strLogName" name="hidV_strLogName" value="<% = apstrLogName %>" />     <!--ログ名-->
	    <input type="hidden" id="hidV_intFcKubun" name="hidV_intFcKubun" value="<% = apintFcMode %>" />      <!--FC区分-->
	    <input type="hidden" id="hidV_lngKigyoCd" name="hidV_lngKigyoCd" />                                  <!--選択企業ｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_intUnit"    name="hidV_intUnit">                                       <!--発注分類設定単位-->
	    <input type="hidden" id="hidV_intGyotaiCd"name="hidV_intGyotaiCd">                                   <!--業態ｺｰﾄﾞ-->	 
	    <input type="hidden" id="hidV_intTenpoCd" name="hidV_intTenpoCd">                                    <!--店舗ｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_strHacchuCd"name="hidV_strHacchuCd">                                   <!--発注分類ｺｰﾄﾞ（カンマ区切り）-->
	    <input type="hidden" id="hidV_intTitleCd" name="hidV_intTitleCd">                                    <!--ﾀｲﾄﾙｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_intFormat"  name="hidV_intFormat">                                     <!--フォーマット-->
	    <input type="hidden" id="hidV_strPhase"   name="hidV_strPhase" value="<%= aphidPhase %>">            <!--hidPhase-->
	    <input type="hidden" id="hidV_intPreviewMode" name="hidV_intPreviewMode">                            <!--出力ｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_intFoodInfo" name="hidV_intFoodInfo">                                   <!--食材情報-->
	    <input type="hidden" id="hidV_strKitenDay" name="hidV_strKitenDay">                                   <!--基準日-->
	    <input type="hidden" id="hidV_GyomuOr"     name="hidV_GyomuOr">                                       <!--使用業務区分(発注・在庫)-->
	    <input type="hidden" id="hidV_GyomuHacchu" name="hidV_GyomuHacchu">                                   <!--使用業務区分(発注でのみ使用)-->	    
	    <input type="hidden" id="hidV_GyomuZaiko"  name="hidV_GyomuZaiko">                                    <!--使用業務区分(在庫でのみ使用)-->
	    <input type="hidden" id="hidV_strKitenDay2" name="hidV_strKitenDay2" value="<%= apstrKitenDay %>">   <!--基点日-->
	    <!-- PDF帳票設定用 -->
	    <input type="hidden" name="hidPage">
	    <input type="hidden" name="hidDate">
	    <input type="hidden" name="hidTime">	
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
' 帳票用
'--------------------------------------------------
%>
<div id="divChouhyou" style="height:auto;">
</div>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
