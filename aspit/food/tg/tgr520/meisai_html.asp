<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<% If agblnDebugMode = True Then %>
【tgr520】▼情報表示部DIV▼<br>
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
	    <td colspan="2" class="cell_header cell_center">
	        出力条件
	    </td>	  
	</tr>
	<tr>	
		<td class="cell_header">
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
	    <td colspan="2" class="cell_header cell_center">
	        表示条件
	    </td> 
	</tr>
	<tr>
		<td class="cell_header">
	        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'tgr520_OutputSort')">出力順</span>
	    </td>
	    <td class="cell_field" colspan="3">
	        <label for="rdoOutput_<%=P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY %>">
		        <input type="radio" name="rdoOutput" id="rdoOutput_<%=P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY %>" value="<%=P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY %>" 
		        <% = cfCompareToChecked(apintOutput, P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY) %>>	  
	            仕入先／優先順位順
	        </label>
	        
		    <label for="rdoOutput_<%=P_CON_OUTPUT_SORT_LOCATION %>">
		        <input type="radio" name="rdoOutput" id="rdoOutput_<%=P_CON_OUTPUT_SORT_LOCATION %>" value="<%=P_CON_OUTPUT_SORT_LOCATION %>" 
		        <% = cfCompareToChecked(apintOutput, P_CON_OUTPUT_SORT_LOCATION) %>>	  
	            ロケーション順
	        </label>
	    </td>
	</tr>	
	<tr>
	    <td colspan="2" class="cell_header cell_center">
	        絞込条件
	    </td> 
	</tr>	
    </tr>
    <%'■ログインユーザが「店舗」の場合 %>
    <% If apstrComType = CON_TENPO Then %>
    <tr name="NmTenpo" style="display:none">
    <% Else %>
    <tr name="NmTenpo">
    <% End If %>
        <td class="cell_header" nowrap>
	        店舗名
        </td>	        
	    <td class="cell_field" style="padding: 3px;" name="NmTenpo" colspan="3">		   
	        <select id="idTenpoSelector" name="selTenpo" class="sel_100per">
	        </select>
	        <input type="hidden" id="idTenpoSelector_InitValue" value="">           
	        <input type="hidden" id="idTenpoSelector_FlagNoSelect" value="0">        
            <input type="hidden" id="idTenpoSelector_FlagTenpoTanka"    value="9">
            <input type="hidden" id="idTenpoSelector_FlagHacchuBunrui"  value="0">
            <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
            <input type="hidden" id="idTenpoSelector_FlagKeepSelected"  value="0">
            <input type="hidden" id="idTenpoSelector_ValueType" value="<%= G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
	    </td>
    </tr>
    
    <!-- 基準日 -->
	<tr>    
	    <td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'TGR520_KijunDate')">基準日</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <div class="left">
        		<!-- 年 -->
                <select id="idRecordYear" name="selRecord" class="txtNum4" onchange="afGetYoubi();">
                    <% Call csMakeNumberListStep(Year(cfSetDatetime) - 1, Year(cfSetDatetime) + 1, 1, 4, Cstr(Year(cfSetDatetime)), null, false) %>
                </select> 年
		        
		        <!--月-->
		        <select id="idRecordMonth" name="selRecord" class="txtNum2" onchange="afGetYoubi();">
		            <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Month(cfSetDatetime), 2), null, false) %>
		        </select> 月
        		
		        <!--日-->
		        <select id="idRecordDay" name="selRecord" class="txtNum2" onchange="afGetYoubi();">
		            <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Day(cfSetDatetime), 2), null, false) %>
		        </select> 日
                
                <!--曜日-->
		        <font id="idRecordYoubi"></font>&nbsp;
        		
		        <!-- カレンダー -->
	            <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				        onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', afGetYoubi2, '<%= Year(cfSetDatetime) - 1%>', '<%= Year(cfSetDatetime) + 1%>', 200, 100);">															
                
	            <input type="hidden" id="strYokugetsuEndDay" name="strYokugetsuEndDay" value="<%= apstrYokugetsuEndDay %>">     <!--翌月在庫期間終了日-->
		    </div>
		</td>
	</tr>
	<%'発注分類(店舗) %>
	<tr id="idHacchuBunrui_Tenpo" name="HacchuTenpo">
		<td class="cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idHacchuTenpoSelector" name="selHacchuBunrui" class="sel_100per" size="5" multiple>
			</select>    
            <input type="hidden" id="idHacchuTenpoSelector_InitValue"    value="">
            <input type="hidden" id="idHacchuTenpoSelector_FlagNoSelect" value="2">
            <input type="hidden" id="idHacchuTenpoSelector_IdTenpoSelect" value="idTenpoSelector">
            <input type="hidden" id="idHacchuTenpoSelector_UseDateFrom"  value="<% cwStr(apstrZaikoShimeGetsuStartDay) %>">
            <input type="hidden" id="idHacchuTenpoSelector_UseDateTo"  value="<% cwStr(apstrYokugetsuEndDay) %>">
            <input type="hidden" id="idHacchuTenpoSelector_ValueType"    value="<% cwStr(G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE) %>">
			<input type="hidden" id="idHacchuTenpoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI %>">  
            <input type="hidden" id="idHacchuTenpoSelector_ProcId"      value="<% cwStr(SESSION("PROCID")) %>">
		</td>
	</tr>	
	<%'◆使用業務表示制御 %>
	<tr>
	    <td class="cell_header">
			<label>使用業務区分</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_OR %>"     id="chkGyomu_<%=P_CON_GYOMU_OR %>"     <%= apstrGyomu_Or %>> <label for="chkGyomu_<%=P_CON_GYOMU_OR %>">在庫・発注で使用</label>
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" id="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" <%= apstrGyomu_Hacchu %>> <label for="chkGyomu_<%=P_CON_GYOMU_HACCHU %>">発注でのみ使用</label>
	        <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  id="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  <%= apstrGyomu_Zaiko %>> <label for="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>">在庫でのみ使用</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_header">
			<label>対象食材</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <input type="checkbox" name="chkKeppinOrFriwake" id="chkKeppinOrFriwake"><label for="chkKeppinOrFriwake">欠品・振分商品のみ</label>
		</td>
	</tr>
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
	<input type="hidden" id="lngDisplayCount"   />        <!--表示件数（Ajax受け渡し) -->
	
	<%'帳票表示プレビュー用%>	
    <form name="frmPreview" id="frmPreview" action="../tgr520/preview_submit.asp" method="POST" target="_self" onsubmit="return false">
	    <input type="hidden" id="hidV_strLogName" name="hidV_strLogName" value="<% = agstrLogName %>" />     <!--ログ名-->
	    <input type="hidden" id="hidV_intFcKubun" name="hidV_intFcKubun" value="<% = apintFcMode %>" />      <!--FC区分-->
	    <input type="hidden" id="hidV_lngKigyoCd" name="hidV_lngKigyoCd" />                                  <!--選択企業ｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_intUnit"    name="hidV_intUnit">                                       <!--発注分類設定単位-->
	    <input type="hidden" id="hidV_intGyotaiCd"name="hidV_intGyotaiCd">                                   <!--業態ｺｰﾄﾞ-->	 
	    <input type="hidden" id="hidV_intTenpoCd" name="hidV_intTenpoCd">                                    <!--店舗ｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_strHacchuCd"name="hidV_strHacchuCd">                                   <!--発注分類ｺｰﾄﾞ（カンマ区切り）-->
	    <input type="hidden" id="hidV_intTitleCd" name="hidV_intTitleCd">                                    <!--ﾀｲﾄﾙｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_intPreviewMode" name="hidV_intPreviewMode">                            <!--出力ｺｰﾄﾞ-->
	    <input type="hidden" id="hidV_strKizyunDay" name="hidV_strKizyunDay">                                <!--基準日-->
	    <input type="hidden" id="hidV_GyomuOr"     name="hidV_GyomuOr">                                       <!--使用業務区分(発注・在庫)-->
	    <input type="hidden" id="hidV_GyomuHacchu" name="hidV_GyomuHacchu">                                   <!--使用業務区分(発注でのみ使用)-->	    
	    <input type="hidden" id="hidV_GyomuZaiko"  name="hidV_GyomuZaiko">                                    <!--使用業務区分(在庫でのみ使用)-->  
	    <input type="hidden" id="hidV_KeppinOrFriwake" name="hidV_KeppinOrFriwake">                           <!--対象食材(欠品・振分商品のみ)-->
	    <input type="hidden" id="hidV_strKitenDay" name="hidV_strKitenDay" value="<%= apstrKitenDay %>">     <!--基点日-->
	    <input type="hidden" id="hidV_intKessanDay"  name="hidV_intKessanDay"  value="<%= apintKessanDay %>">      <!--決算日-->
	    <input type="hidden" id="hidV_intGatsudoFlg" name="hidV_intGatsudoFlg" value="<%= apintGatsudoFlg %>">     <!--月度ﾌﾗｸﾞ-->
        <input type="hidden" id="hidV_ZaikoShimeGetsuStartDay"  value="<% cwStr(apstrZaikoShimeGetsuStartDay) %>">  <!--在庫締年月度開始日-->
        <input type="hidden" id="hidV_ZaikoKikanYokugetsuEndDay" value="<% cwStr(apstrYokugetsuEndDay) %>">         <!--在庫期間翌月終了日-->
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
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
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
%>
