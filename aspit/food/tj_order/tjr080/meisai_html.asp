<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.11 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
	Dim xIdx
	
    
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
If apblnConst_DebugMode Then
%>
▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:730px; padding:10px;">
	<table>
	<colgroup>
		<col width="90px" />
		<col width="120px" />
		<col width="100px" />
		<col width="120px" />
		<col width="90px" />
		<col width="120px" />
		<col width="90px" />
		<col width="120px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン仕入先CD</td>
		<td>
			<% = aplngLogonShiiresakiCd %>
		</td>
		<td>ログオン営業所CD</td>
		<td>
			<% = apintLogonEigyoshoCd %>
		</td>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
	</tr>
	</table>
</div>
<%
End If

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:840px">
    <form method="POST" name="frmSearch" onsubmit="return false" target="_self">

    <%'タブレット表示時にリセットボタンがずれるためテーブルを二重化 %>
	<table width="100%">
	<tr><td>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="700px">
	</colgroup>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field">
		    <select id="sel_MaxCount" name="sel_MaxCount" class="selNum4">
		    <% For xIdx = 0 To UBound(aparrMaxCount) %>
			    <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
		    <% Next %>
		    </select>
		    &nbsp;件
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			出力形式
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoOutputForm" id="rdoOutputForm_<%=P_CON_OUTPUT_FORM_MEISAI_SINGLE %>" class="rdoOutputForm" value="<%=P_CON_OUTPUT_FORM_MEISAI_SINGLE %>" <% = cfCompareToChecked(apintOutputForm, P_CON_OUTPUT_FORM_MEISAI_SINGLE) %>>
			<label for="rdoOutputForm_<%=P_CON_OUTPUT_FORM_MEISAI_SINGLE %>">単票(6行明細)</label>
			<input type="radio" name="rdoOutputForm" id="rdoOutputForm_<%=P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO %>" class="rdoOutputForm" value="<%=P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO %>" <% = cfCompareToChecked(apintOutputForm, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO) %>>
			<label for="rdoOutputForm_<%=P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO %>">一覧(6行明細×4伝票)</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>
			<span id="UriagebiLbl">売上日</span>
		</td>
		<td class="cell_field">
			<%Call asSet_Date() %>
		</td>
	</tr>
    <tr>
		<td class="cell_header">
			伝票
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoDenpyoFilter" id="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_ALL %>" class="rdoDenpyoFilter" value="<%=P_CON_DENPYO_FILTER_ALL %>" <% = cfCompareToChecked(apintDenpyoFilter, P_CON_DENPYO_FILTER_ALL) %>>
			<label for="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_ALL %>">全伝票</label>
			<input type="radio" name="rdoDenpyoFilter" id="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_ORDER_INPUT %>" class="rdoDenpyoFilter" value="<%=P_CON_DENPYO_FILTER_ORDER_INPUT %>" <% = cfCompareToChecked(apintDenpyoFilter, P_CON_DENPYO_FILTER_ORDER_INPUT) %>>
			<label for="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_ORDER_INPUT %>">発注入力分</label>
            <input type="radio" name="rdoDenpyoFilter" id="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_NEW %>" class="rdoDenpyoFilter" value="<%=P_CON_DENPYO_FILTER_NEW %>" <% = cfCompareToChecked(apintDenpyoFilter, P_CON_DENPYO_FILTER_NEW) %>>
			<label for="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_NEW %>">新規伝票(追加伝票+返品伝票) </label>
            <input type="radio" name="rdoDenpyoFilter" id="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_ADD %>" class="rdoDenpyoFilter" value="<%=P_CON_DENPYO_FILTER_ADD %>" <% = cfCompareToChecked(apintDenpyoFilter, P_CON_DENPYO_FILTER_ADD) %>>
			<label for="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_ADD %>">追加伝票</label>
            <input type="radio" name="rdoDenpyoFilter" id="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_RETURNS %>" class="rdoDenpyoFilter" value="<%=P_CON_DENPYO_FILTER_RETURNS %>" <% = cfCompareToChecked(apintDenpyoFilter, P_CON_DENPYO_FILTER_RETURNS) %>>
			<label for="rdoDenpyoFilter_<%=P_CON_DENPYO_FILTER_RETURNS %>">返品伝票</label>
		</td>
	</tr>
	<% If apEigyoshoResultFlg Then %>
	<tr>
		<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki">
			営業所名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idEigyoshoSelector" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="idEigyoshoSelector_9999AllAnd0None"  value="1">
            <% If apintLogonEigyoshoCd <> 0 Then %>
                <input type="hidden" aspitignore="true" id="idEigyoshoSelector_InitValue"  value="<% = apintLogonEigyoshoCd %>">
            <%End If %>
		</td>
	</tr>
	<%End If %>
    <% If apblnHaisouRouteFlg Then %>
        <tr>
	    	<td class="cell_header">
	    		配送ルートグループ
	    	</td>
	    	<td class="cell_field">
	    	    <select id="selRoutegp" name="selRoutegp" class="sel_100per" >
                </select>
				<input type="hidden" aspitignore="true" id="selRoutegp_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="selRoutegp_FlagNoSelect"  value="2">
				<input type="hidden" aspitignore="true" id="selRoutegp_IdEigyoshoSelect"  value="idEigyoshoSelector">
	    	</td>
	    </tr>
        <tr>
	    	<td class="cell_header">
	    		配送ルート
	    	</td>
	    	<td class="cell_field">
	    	    <select id="selRoute" name="selRoute" class="sel_100per">
                </select>
				<input type="hidden" aspitignore="true" id="selRoute_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="selRoute_FlagNoSelect"  value="2">
				<input type="hidden" aspitignore="true" id="selRoute_IdRouteGroupSelect"  value="selRoutegp">
				<input type="hidden" aspitignore="true" id="selRoute_IdEigyoshoSelect"  value="idEigyoshoSelector">
	    	</td>
	    </tr>
    <% End If %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki">
			企業名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		    
		<td class="cell_field">
		    <select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO %>">
			<input type="hidden" aspitignore="true" id="idKigyoSelector_IdEigyoshoSelect"  value="idEigyoshoSelector">
            <input type="hidden" id="idKigyoSelector_ExcludeUnavailable" value="1">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field">
		    <select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
		    </select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" aspitignore="true" id="idTenpoSelector_IdEigyoshoSelect"  value="idEigyoshoSelector">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idTenpoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO %>">
            <input type="hidden" id="idTenpoSelector_ExcludeUnavailable" value="1">
		</td>
	</tr>

	<tr id="Tr_Kamokuselector" class="nodisp">
		<td class="cell_header">
			科目名
		</td>
		<td class="cell_field">
		    <select id="idKamokuSelector" name="selKamoku" class="sel_100per">
			</select>
			<input type="hidden" id="idKamokuSelector_InitValue"         value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"      value="2">
			<input type="hidden" id="idKamokuSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_KAMOKU %>">
			<input type="hidden" id="idKamokuSelector_ValueType"         value="<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"      value="<% = G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_CostKubun"         value="<% = G_CON_S_KAMOKU_SELECT_COST_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun" value="<% = G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU %>,<% = G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_HACCHU_SHIIRE_ZAIKO %>">
		</td>
	</tr>
	<% If apDenshiChoboFlg Then %>
		<tr>
			<td class="cell_header">
				出荷金額
			</td>
			<td class="cell_field">
				<input type="text" id="strSyukkaKingakuFrom" class="txtAlphabet txtNum8">
				<label class="unit">円</label>
				<label> ～ </label>
				<input type="text" id="strSyukkaKingakuTo" class="txtAlphabet txtNum8">
				<label class="unit">円</label>
			</td>
		</tr>
	<% End If %>

	</table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			出力区分
		</td>
		<td class="cell_field" id ="Td_OutputKubun" >
		    <input type="radio" name="rdoOutputKubun" id="rdoOutputKubun_<%=P_CON_OUTPUT_KUBUN_FIXED %>" class="OutputKubun" value="<%=P_CON_OUTPUT_KUBUN_FIXED %>" <% = cfCompareToChecked(apintOutputKubun, P_CON_OUTPUT_KUBUN_FIXED) %>>
			<label for="rdoOutputKubun_<%=P_CON_OUTPUT_KUBUN_FIXED %>">確定分のみ</label>
			<input type="radio" name="rdoOutputKubun" id="rdoOutputKubun_<%=P_CON_OUTPUT_KUBUN_ALL %>" class="OutputKubun" value="<%=P_CON_OUTPUT_KUBUN_ALL %>" <% = cfCompareToChecked(apintOutputKubun, P_CON_OUTPUT_KUBUN_ALL) %>>
			<label for="rdoOutputKubun_<%=P_CON_OUTPUT_KUBUN_ALL %>">全て</label>
		</td>
		<td class="cell_header cell_FourDenpyoMeisai nodisp" style="width:100px;">
			控え出力方法
		</td>
		<td class="cell_field cell_FourDenpyoMeisai nodisp">
		    <input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_<%=P_CON_OUTPUT_ORDER_DENPYO %>" class="OutputOrder" value="<%=P_CON_OUTPUT_ORDER_DENPYO %>" <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_DENPYO) %>>
			<label for="rdoOutputOrder_<%=P_CON_OUTPUT_ORDER_DENPYO %>">伝票毎</label>
			<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_<%=P_CON_OUTPUT_ORDER_MAIN_SUB %>" class="OutputOrder" value="<%=P_CON_OUTPUT_ORDER_MAIN_SUB %>" <% = cfCompareToChecked(apintOutputOrder, P_CON_OUTPUT_ORDER_MAIN_SUB) %>>
			<label for="rdoOutputOrder_<%=P_CON_OUTPUT_ORDER_MAIN_SUB %>">最後にまとめる</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_FourDenpyoMeisai nodisp" rowspan="2">
			表示条件
		</td>
		<td class="cell_field cell_FourDenpyoMeisai nodisp" style="width:200px;">
		    <input type="checkbox" name="chkDisp_KamokuSum" id="chkDisp_KamokuSum" value="1" <% = cfCompareToChecked(apintDispKamokuSum, 1) %>>
			<label for="chkDisp_KamokuSum">科目計出力</label>
		</td>
		<td class="cell_header cell_FourDenpyoMeisai nodisp" style="width:100px;" rowspan="2">
			出力対象
		</td>
		<td class="cell_field cell_FourDenpyoMeisai nodisp" style="width:350px;">
		    <input type="checkbox" name="chkOutput_NohinMain" id="chkOutput_NohinMain" value="1" <% = cfCompareToChecked(apintOutputNohinMain, 1) %>>
			<label for="chkOutput_NohinMain">納品明細書</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field cell_FourDenpyoMeisai nodisp" style="width:200px;">
			<input type="checkbox" name="chkDisp_AllSum" id="chkDisp_AllSum" value="1" <% = cfCompareToChecked(apintDispAllSum, 1) %> >
			<label for="chkDisp_AllSum">総計出力</label>
		</td>
		<td class="cell_field cell_FourDenpyoMeisai nodisp" style="width:350px;">
			<input type="checkbox" name="chkOutput_NohinSub" id="chkOutput_NohinSub" value="1" <% = cfCompareToChecked(apintOutputNohinSub, 1) %> >
			<label for="chkOutput_NohinSub">納品明細書（控）</label>
		</td>
	</tr>
	</table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
	    <td class="cell_header">
	        出力情報（控）
	    </td>
	    <td class="cell_field" colspan="2">
	        <input type="checkbox" name="chkOutputInfo_Gyosha" id="chkOutputInfo_Gyosha" value="1" <% = cfCompareToChecked(apintOutputInfoGyosha, 1) %> >
			<label for="chkOutputInfo_Gyosha">業者情報（控の商品情報に業者食材CD、業者食材名称を表示）</label>
	    </td>
	</tr>
	<tr>
	    <td class="cell_header">
	        伝票発行
	    </td>
	    <td class="cell_field" colspan="2">
	        <input type="radio" name="rdoDenpyoPublish" id="rdoDenpyoPublish_<%=P_CON_DENPYO_PUBLISH_ALL%>" value="<%=P_CON_DENPYO_PUBLISH_ALL%>" <% = cfCompareToChecked(apintDenpyoPublishKubun, P_CON_DENPYO_PUBLISH_ALL) %> >
			<label for="rdoDenpyoPublish_<%=P_CON_DENPYO_PUBLISH_ALL%>">全て</label>
			
			<input type="radio" name="rdoDenpyoPublish" id="rdoDenpyoPublish_<%=P_CON_DENPYO_PUBLISH_NOTYET%>" value="<%=P_CON_DENPYO_PUBLISH_NOTYET%>" <% = cfCompareToChecked(apintDenpyoPublishKubun, P_CON_DENPYO_PUBLISH_NOTYET) %> >
			<label for="rdoDenpyoPublish_<%=P_CON_DENPYO_PUBLISH_NOTYET%>">未発行</label>
			
			<input type="radio" name="rdoDenpyoPublish" id="rdoDenpyoPublish_<%=P_CON_DENPYO_PUBLISH_PUBLISHED%>" value="<%=P_CON_DENPYO_PUBLISH_PUBLISHED%>" <% = cfCompareToChecked(apintDenpyoPublishKubun, P_CON_DENPYO_PUBLISH_PUBLISHED) %> >
			<label for="rdoDenpyoPublish_<%=P_CON_DENPYO_PUBLISH_PUBLISHED%>">発行済</label>
	    </td>
	</tr>
	<tr>
	    <td class="cell_header">
			配送パターン
		</td>
		<td class="cell_field" style="width:280px; border-right:none;">
		    <select id="idHaisouPatternSelector" name="selHaisouPattern" class="sel_100per" size="5" multiple>
		    </select>
		    <input type="hidden" id="idHaisouPatternSelector_InitValue"     value="<% = 0 %>">
		    <input type="hidden" id="idHaisouPatternSelector_FlagNoSelect"  value="2" >
		    <input type="hidden" id="idHaisouPatternSelector_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>" >
		    <input type="hidden" id="idHaisouPatternSelector_CouplingType"     value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>" >
		    <input type="hidden" id="idHaisouPatternSelector_IdKigyoSelect" value="idKigyoSelector" >
		    <input type="hidden" id="idHaisouPatternSelector_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
		    <input type="hidden" id="idHaisouPatternSelector_ReferHacchuControl"  value="1" /> 
            <input type="hidden" id="idHaisouPatternSelector_SpecialValueLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN %>">
		</td>
		<td class="cell_field" style="border-left:none;">
		    <input type="checkbox" name="chkOutput_HaisouPattern" id="chkOutput_HaisouPattern"  value="1" <% = cfCompareToChecked(apintOutputHaisouPattern, 1) %> >
			<label for="chkOutput_HaisouPattern">配送パターンを出力する</label><br>
		    <input type="checkbox" name="chkKaiPage_HaisouPattern" id="chkKaiPage_HaisouPattern" class="FourDenpyoItem nodisp" value="1" <% = cfCompareToChecked(apintKaiPageHaisouPattern, 1) %> >
			<label for="chkKaiPage_HaisouPattern" class="FourDenpyoItem nodisp">配送パターンで改ページする</label>
		    
		</td>
	</tr>
    <% If apblnHaisouRouteFlg Then %>
    <tr>
		<td class="cell_header">
			表示順
		</td>
		<td class="cell_field" colspan="2">
			<input type="radio" name="rdoDispOrder" id="rdoDispOrder_<%=P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO %>" class="rdoDispOrder" value="<%=P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO %>" <% = cfCompareToChecked(aplngDispOrder, P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO) %>>
			<label for="rdoDispOrder_<%=P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO %>"><%' JavaScriptにてラベルセット '%></label>
			<input type="radio" name="rdoDispOrder" id="rdoDispOrder_<%=P_CON_ORDER_HAISOUROUTE_DENPYO %>" class="rdoDispOrder" value="<%=P_CON_ORDER_HAISOUROUTE_DENPYO %>" <% = cfCompareToChecked(aplngDispOrder, P_CON_ORDER_HAISOUROUTE_DENPYO) %>>
			<label for="rdoDispOrder_<%=P_CON_ORDER_HAISOUROUTE_DENPYO %>">配送ルート、企業伝票番号順</label>
		</td>
	</tr>
    <% End If %>
	
	</table>
    <div style="margin:10px;">
        <span style="color:red;">※納品明細書の宛名・自社表示名称は＜取引設定マスタ＞で設定が可能です。<br />宛名としてFCオーナー名を表示させたい場合も＜取引設定マスタ＞で設定を行ってください。</span>
    </div>
	<!-- リセットボタン -->
	<table align="right">
	    <tr>
	        <td>
	            <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" name="imgReset" alt="入力リセット" class="img_right img_button">
	        </td>
	    </tr>
	</table>
	
	</td></tr>
	</table>  
	
	<%'営業所セレクトボックス表示用hidden項目%>
    <input type="hidden" id="blnEigyoshoResultFlg"      value="<%= cfIIf(apEigyoshoResultFlg, 1, 0) %>" />
	<%'出荷金額表示用hidden項目%>
    <input type="hidden" id="binDenshiChoboFlg"      value="<%= cfIIf(apDenshiChoboFlg, 1, 0) %>" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		    name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	    name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	    name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		    name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			    name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			    value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	    value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	    value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	    value="afAjaxSearch_EscapeSJIS" />
                	
	<%'画面表示時取得値用hidden項目 %>
	<input type="hidden" id="hidReducedTaxStartDate"		        name="hidReducedTaxStartDate"			value="<%cwStr(apstrReducedTaxStartDate) %>"> <%'[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] %>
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

'営業所検索レイヤー
Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(false)
'企業検索レイヤー
Call csCreateKigyoSearchLayerHtml_Shiiresaki(false)
'店舗検索レイヤー
Call csCreateTenpoSearchLayerHtml_Shiiresaki(false)

%>

<%
End Sub

Sub asSet_Date()
'************************************************************************
'*  関数名　　  : Sub asSet_Date() 
'*  機能概要　  : 検索条件部・対象期間の設定
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : デフォルト値 From：システム日付
'*                             To  ：システム日付
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
    Dim xTaisyoYear_From      'From年
    Dim xTaisyoMonth_From     'From月
    Dim xTaisyoDay_From       'From日
    Dim xTaisyoYear_To        'To年
    Dim xTaisyoMonth_To       'To月
    Dim xTaisyoDay_To         'To日
    
    Dim xYear_First			  'セレクトボックス・年最小値
    Dim xYear_Last			  'セレクトボックス・年最大値
    
    
    '--対象期間Fromの初期値
    xTaisyoYear_From  = DatePart("yyyy",Date())	'システム年
    xTaisyoMonth_From = DatePart("m",Date())	'システム月
    xTaisyoDay_From   = DatePart("d",Date())	'システム日
    
    '--対象期間Toの初期値
    xTaisyoYear_To   = DatePart("yyyy",Date())	'システム年
    xTaisyoMonth_To  = DatePart("m",Date())		'システム月
    xTaisyoDay_To    = DatePart("d",Date())		'システム日
    
    If apDenshiChoboFlg Then
    	xYear_First = DatePart("yyyy",dateadd("yyyy",-10,Date()))	'システム年 - 10年(電子帳簿保存利用仕入先の場合)
    Else 
    	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,Date()))	'システム年 - 1年
    End If
	xYear_Last  = DatePart("yyyy",dateadd("yyyy",1,Date()))		'システム年 + 1年
	
%>	

	    <!--年セット-->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="From_Year" name="From_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=xTaisyoYear_From%>"  onChange="afGetYoubi_From();">&nbsp;年
	    <% Else %>
	 	<select size="1" id="From_Year" name="From_Year" class="selNum4" onChange="afGetYoubi_From();">
	 	    <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFill(xTaisyoYear_From,4), null, false) %>
	 	</select>
	 	年
		<%End If %>
		
			
	    <!--月セット-->
	 	<select size="1" id="From_Month" name="From_Month" class="selNum2" onChange="afGetYoubi_From();">
	 	<% Call csMakeNumberListStep(1,12,1,2,cfZeroFill(xTaisyoMonth_From,2),null,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="From_Day" name="From_Day" class="selNum2" onChange="afGetYoubi_From();">
	 	<% Call csMakeNumberListStep(1,31,1,2,cfZeroFill(xTaisyoDay_From,2),null,false) %>
	 	</select>
	 	日
	 	<font id="From_Youbi"></font>&nbsp;
	 	<!--「単票」検索時のカレンダー-->
		<img name = "Calender_From" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender NormalMeisaiItem nodisp" alt="カレンダーを表示します" onclick="csSetCalender('From_Year', 'From_Month', 'From_Day', '売上日From', null,afGetYoubi_From, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
		<!--「一覧」検索時のカレンダー-->
		<img name = "Calender_From" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender FourDenpyoItem nodisp" alt="カレンダーを表示します" onclick="csSetCalender('From_Year', 'From_Month', 'From_Day', '<%=apstrUriagebi %>From', null,afGetYoubi_From, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);" />
		
		&nbsp;～&nbsp;
		
        <!--年セット-->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="To_Year" name="To_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=xTaisyoYear_To%>"  onChange="afGetYoubi_To();">&nbsp;年
	    <% Else %>
	 	<select size="1" id="To_Year" name="To_Year" class="selNum4" onChange="afGetYoubi_To();">
	 	    <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFill(xTaisyoYear_To,4), null, false) %>
	 	</select>
	 	年
		<%End If %>
		
			
	    <!--月セット-->
	 	<select size="1" id="To_Month" name="To_Month" class="selNum2" onChange="afGetYoubi_To();">
	 	<% Call csMakeNumberListStep(1,12,1,2,cfZeroFill(xTaisyoMonth_To,2),null,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="To_Day" name="To_Day" class="selNum2" onChange="afGetYoubi_To();">
	 	<% Call csMakeNumberListStep(1,31,1,2,cfZeroFill(xTaisyoDay_To,2),null,false) %>
	 	</select>
	 	日
	 	<font id="To_Youbi"></font>&nbsp;
		<!--「単票」検索時のカレンダー-->
		<img name = "Calender_To" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender NormalMeisaiItem nodisp" alt="カレンダーを表示します" onclick="csSetCalender('To_Year', 'To_Month', 'To_Day', '売上日To', null,afGetYoubi_To, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
        <!--「一覧」検索時のカレンダー-->
        <img name = "Calender_To" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender FourDenpyoItem nodisp" alt="カレンダーを表示します" onclick="csSetCalender('To_Year', 'To_Month', 'To_Day', '<%=apstrUriagebi %>To', null,afGetYoubi_To, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
        
<%End Sub%>

