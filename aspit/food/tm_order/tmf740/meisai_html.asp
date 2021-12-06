<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*              : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xIdx
	Dim chk1
	Dim chk2
	Dim chk3
	Dim chk4
	Dim chk5
	chk1=""
	chk2=""
	chk3=""
	chk4=""
	chk5=""
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
<form name="frmJyoken" id="idFrmJyoken" action="../tmf740/default.asp" method="POST" target="_self" onsubmit="return false">
	<table width="100%" class="tbl_radius tbl_shadow">
	<colgroup>
	    <col width="118px" />
	    <col width="auto" />
	    <col width="110px" />
	    <col width="auto" />
	</colgroup>
	<tr>
		<td class="common_search_cell_header" colspan="4" style="text-align: center">
			表示条件
		</td>
    </tr>
	<tr>
	    <td class="common_search_cell_header">
		    表示件数
		</td>
		<td class="cell_field" colspan="1">
		    <select id="sel_MaxCount" class="selNum3" >
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintC_MaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>&nbsp;件
		</td>
        <td class="common_search_cell_header" >
	        表示順
	    </td>
		<td class="cell_field" colspan="1" style="width:280px;">
			<select id="selDisplayPattern" style="width:100%;">
                <%Call csMakeTblList3(apResultDisplayPattern.RecordTbl, apResultDisplayPattern.RecordCnt, 0, 1, NULL, NULL, NULL) %>
			</select>
		</td>
	</tr>
	<!--店舗ログイン時は非表示-->
    <% If apstrComType <> CON_TENPO Then %>
	<tr>
	    <td class="common_search_cell_header" >
	        発注分類設定単位
	    </td>
	    <% 
	    If apintC_Unit = P_CON_UNIT_DEFAULT Then
	        chk1 = "checked"
	       Else
	        chk2 = "checked"
	       End If
	    %>
	    <td class="cell_field" colspan="3">
		    <input type="radio" name="rdoUnit" id="rdoUnit_<%=P_CON_UNIT_GYOTAI %>" value="<%=P_CON_UNIT_GYOTAI %>" <%=chk1%>>
	        <label for="rdoUnit_<%=P_CON_UNIT_GYOTAI %>">業態</label>
		    <input type="radio" name="rdoUnit" id="rdoUnit_<%=P_CON_UNIT_TENPO %>" value="<%=P_CON_UNIT_TENPO %>"   <%=chk2%>>
	        <label for="rdoUnit_<%=P_CON_UNIT_TENPO %>">店舗</label>
	    </td>
    </tr>
    <% End If %>
    <tr>
		<td class="common_search_cell_header" colspan="4" style="text-align: center">
			発注分類絞込条件
		</td>
    </tr>
    <!--仕入先ログイン時のみ表示-->   
    <% If apstrComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
			企業名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="0">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="0">
			<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
			<input type="hidden" id="idKigyoSelector_ValueType" value="0">
		</td>
	</tr>
	<% End If %>
	<!--店舗ログイン時は非表示-->   
    <% If apstrComType <> CON_TENPO Then %>
	<tr>	    
		<td class="common_search_cell_header">
			業態名			
		</td>
		<td class="cell_field" style="padding: 3px;" id="idGyotaicol">
			<select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idGyotaiSelector_InitValue"          value="<% = 0 %>">
            <input type="hidden" id="idGyotaiSelector_FlagNoSelect"       value="1">
            <input type="hidden" id="idGyotaiSelector_FlagHacchuBunrui"   value="0">
            <input type="hidden" id="idGyotaiSelector_IdKigyoSelect"      value="idKigyoSelector">
            <input type="hidden" id="idGyotaiSelector_FlagKeepSelected"   value="0">
            <%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
                <input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector" >
            <%End If %>
		</td>
        <% If apstrComType = CON_SIIRE Then %>
            <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" name="aaa" nowrap>
        <% Else %>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond" name="aaa" nowrap>
	    <% End If %>
		    店舗名
		    <img id="idSearch_Glass" src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	        <input type="hidden" class="LayerTop" value="" />
	        <input type="hidden" class="LayerLeft" value="350" />
        </td>	        
		<td class="cell_field" style="padding: 3px;" name="aaa">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue" value="<%= 0 %>">
	        <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
	        <input type="hidden" id="idTenpoSelector_FlagTenpoTanka"    value="9">
	        <input type="hidden" id="idTenpoSelector_FlagHacchuBunrui"  value="0">
	        <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
	        <input type="hidden" id="idTenpoSelector_FlagKeepSelected"  value="0">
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
    <% End If %>
    </table>
    <table width="100%" class="tbl_radius tbl_shadow">
    <colgroup>
	    <col width="118px" />
	    <col width="auto" />
	</colgroup>
    <tr>
	    <td class="common_search_cell_header" style="border-top-style: none;">
			<label>発注分類コード</label>
		</td>
		<td class="cell_field" nowrap colspan="3" style="border-top-style: none;">
		    <div class="left">
	            <textarea id="idHacchuCode_Multi" name="HacchuCode" rows="3" style="text-align:right; display:none; width:60px; ime-mode:disabled;"></textarea>
	            <input type="text" id="idHacchuCode_From" name="HacchuCode_From" style="text-align:right; ime-mode:disabled; width:60px;" maxlength="4">
	        </div>
	        <div class="left">
	            <label>&nbsp;～&nbsp;</label>
		        <input type="text" id="idHacchuCode_To" name="HacchuCode_To" style="text-align:right; ime-mode:disabled; width:60px;" Maxlength=4>    		    
		        <input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_VALUE %>" value="<%=P_CON_HACCHURANGE_VALUE %>"
		        <%= cfCompareToChecked(apintC_Range, P_CON_HACCHURANGE_VALUE) %>>
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_VALUE %>">値指定</label>
			    <input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_MULTI %>" value="<%=P_CON_HACCHURANGE_MULTI %>"
			    <%= cfCompareToChecked(apintC_Range, P_CON_HACCHURANGE_MULTI) %>>
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_MULTI %>">複数指定</label>
			    <input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_FRONTMATCH %>" value="<%=P_CON_HACCHURANGE_FRONTMATCH %>"
			    <%= cfCompareToChecked(apintC_Range, P_CON_HACCHURANGE_FRONTMATCH) %>>
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_FRONTMATCH %>">前方一致</label>
			    <input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_FANGE %>" value="<%=P_CON_HACCHURANGE_FANGE %>"
			    <%= cfCompareToChecked(apintC_Range, P_CON_HACCHURANGE_FANGE) %>>
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_FANGE %>">範囲指定</label>
			 </div> 
		</td>	   
	</tr>
	
	<tr>    <!-- 発注分類名 -->
	    <td class="common_search_cell_header">
			<label>発注分類名</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="1">
		    <label>&nbsp;＊&nbsp;</label>
		    <input type="text" id="idHacchuName" name="HacchuName" style="width:250px" Maxlength=20>
		    <label>&nbsp;＊&nbsp;</label>
		</td>
	</tr>
	
	<tr>    <!-- 基準日 -->
	    <td class="common_search_cell_header" rowspan="2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBKijunbi_Hacchu')">基準日</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <div class="left">
		        <!-- 年 -->
	            <%'管理者 %>
	            <% If apstrComType_Sub = CON_ASPIT Then %>
	                <input type="text" id="idRecordYear" name="selRecord" class="txtNum4" value="<%= Left(cfSetDatetime(),4) %>" maxlength="4" style="text-align:right; ime-mode: disabled; vertical-align:middle;"> 年       
		        <% Else %>    
        		
		        <%'管理者以外 %>    
                <select id="idRecordYear" name="selRecord" class="txtNum4">
                    <% Call csMakeNumberListStep(Year(cfSetDatetime) - 2, Year(cfSetDatetime) + 2, 1, 4, Cstr(Year(cfSetDatetime)), 9999, false) %>
                </select> 年
		        <% End If %>
        		
		        <!--月-->
		        <select id="idRecordMonth" name="selRecord" class="txtNum2">
		            <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Month(cfSetDatetime), 2), 99, false) %>
		        </select> 月
        		
		        <!--日-->
		        <select id="idRecordDay" name="selRecord" class="txtNum2">
		            <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Day(cfSetDatetime), 2), 99, false) %>
		        </select> 日
                
                <!--曜日-->
		        <font id="idRecordYoubi"></font>&nbsp;
        		
		        <!-- カレンダー -->
	            <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				        onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', asSet_ShiyouKikan, '<%= Year(cfSetDatetime) - 2%>', '<%= Year(cfSetDatetime) + 1%>', 200, 100);">															
		    </div>
		</td>
	</tr>
	<tr>
	    <td class="cell_field" style="padding: 3px;" colspan="1">
	        <input type="checkbox" name="chkUse_<%=P_CON_DATE_FIN %>"    id="chkUse_<%=P_CON_DATE_FIN %>" checked><label for="chkUse_<%=P_CON_DATE_FIN %>" id="labUse_<%=P_CON_DATE_FIN %>"></label>
	        <input type="checkbox" name="chkUse_<%=P_CON_DATE_NOW %>"    id="chkUse_<%=P_CON_DATE_NOW %>" checked><label for="chkUse_<%=P_CON_DATE_NOW %>" id="labUse_<%=P_CON_DATE_NOW %>"></label>
	        <input type="checkbox" name="chkUse_<%=P_CON_DATE_BEFORE %>" id="chkUse_<%=P_CON_DATE_BEFORE %>" checked><label for="chkUse_<%=P_CON_DATE_BEFORE %>" id="labUse_<%=P_CON_DATE_BEFORE %>"></label>
	    </td>
	</tr>
	
	<%'◆使用業務表示制御 %>
	<% If apblnGyomuShowFlg = True Then %>
	<tr>
	    <td class="common_search_cell_header">
			<label>使用業務区分</label>
		</td>
		<% If apstrC_Or = "true" Then
		    chk3 = "checked='checked'"
		   End If
		   If apstrC_Hacchu = "true" Then
		    chk4 = "checked='checked'"
		   End If
		   If apstrC_Zaiko = "true" Then
		    chk5 = "checked='checked'"
		   End If
		%>
		<td class="cell_field" style="padding: 3px;" colspan="1">
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_OR %>"     id="chkGyomu_<%=P_CON_GYOMU_OR %>"     <%=chk3%>> <label for="chkGyomu_<%=P_CON_GYOMU_OR %>">在庫・発注で使用</label>
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" id="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" <%=chk4%>> <label for="chkGyomu_<%=P_CON_GYOMU_HACCHU %>">発注でのみ使用</label>
	        <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  id="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  <%=chk5%>> <label for="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>">在庫でのみ使用</label>
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="common_search_cell_header" colspan="2" style="text-align: center">
			ダウンロード対象食材
		</td>
    </tr>   
	<tr>
	    <% 
        chk1 = ""
        chk2 = ""
	    If CInt(apintC_Status) = P_CON_STATUS_DEFAULT Then
	        chk1 = "checked"
	       Else
	        chk2 = "checked"
	       End If
	    %>
	    <td class="common_search_cell_header">
			登録状況
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="1">
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_ALL %>" value="<%=P_CON_STATUS_ALL %>" <%=chk1%>>
			    <label for="rdoStatus_<%=P_CON_STATUS_ALL %>">使用可能な全食材</label>
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_CONFIGURED %>" value="<%=P_CON_STATUS_CONFIGURED %>" <%=chk2%>>
			    <label for="rdoStatus_<%=P_CON_STATUS_CONFIGURED %>">各発注分類に登録されている食材</label>
		</td>
	</tr>
	<%'■ログインユーザが「仕入先」の場合 %>
    <% If apstrComType = CON_SIIRE Then %>
        <% 
        chk1 = ""
        chk2 = ""
	    If CInt(apintC_Misyou) = P_CON_UNAPPROVED_INCLUDE_DEFAULT Then
	        chk1 = "checked"
	       Else
	        chk2 = "checked"
	       End If
	    %>
        <tr>
            <td class="common_search_cell_header">
		        <label>企業未承認</label>
	        </td>
	        <td class="cell_field" style="padding: 3px;" colspan="1">
		        <input type="radio" name="rdoUnapproved" id="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE_NOT %>" value="<%=P_CON_UNAPPROVED_INCLUDE_NOT %>" <%=chk1%>>
		            <label for="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE_NOT %>">含まない</label>
		        <input type="radio" name="rdoUnapproved" id="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE %>" value="<%=P_CON_UNAPPROVED_INCLUDE %>" <%=chk2%>>
		            <label for="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE %>">含む</label>
	        </td>
        </tr>
	<% End If %>
	</table>
	
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" style="margin-top:5px">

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
	<!--<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">-->
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonKigyoCd %>">
	
	<input type="hidden" id="hidHacchuCodeTmp" name="hidHacchuCodeTmp">
	<input type="hidden" id="hidPageHoukou"    name="hidPageHoukou">       <!--ページ方向（Ajax受け渡し) -->
	<input type="hidden" id="hidMaxCount"      name="hidMaxCount">         <!--表示件数（Ajax受け渡し) -->

	<input type="hidden" id="hidPageHoukouL"    name="hidPageHoukouL">       <!--ページ方向（Ajax受け渡し) -->	
	
	<input type="hidden" id="H_hidPageHoukou"    name="H_hidPageHoukou">       <!--ページ方向（Ajax受け渡し) -->
	<input type="hidden" id="H_hidMaxCount"      name="H_hidMaxCount">         <!--表示件数（Ajax受け渡し) -->	
	
	<%'--検索条件表示用 %>
	<input type="hidden" id="hidKigyoNm">               <!--選択企業名称-->
	<input type="hidden" id="hidGyotaiNm">              <!--選択業態名称-->
	<input type="hidden" id="hidTenpoNm">               <!--選択店舗名称-->
    </form>
    
    <%'CSVダウンロード用%>
    <form name="frmDownload" id="frmDownload" action="../tmf740/download.asp" method="POST" target="_self" onsubmit="return false">
	    <input type="hidden" name="hidD_LogName"  value="<% = apstrLogName %>" />   <!--ログ名-->
	    <input type="hidden" name="hidD_Unit">                                      <!--発注分類設定単位-->
	    <input type="hidden" name="hidD_Status">                                    <!--登録状況（1:全て 2:設定済み）-->
	    <input type="hidden" id="strWorkCreateDate" name="strWorkCreateDate">       <!--ワーク作成日時-->
        <input type="hidden" id="hidDisplayPattern" name="hidDisplayPattern">       <!--表示順 -->
    </form>
    
    <%'登録状況ダウンロード用（検索時の条件保存）%> 
    <input type="hidden" id="hidZ_Unit"     name="hidZ_Unit">           <!--単位-->	    
    <input type="hidden" id="hidZ_Gyotai"   name="hidZ_Gyotai">         <!--業態ｺｰﾄﾞ-->	
    <input type="hidden" id="hidZ_GyotaiNm" name="hidZ_GyotaiNm">       <!--業態名-->	  
    <input type="hidden" id="hidZ_Tenpo"    name="hidZ_Tenpo">          <!--店舗ｺｰﾄﾞ（カンマ区切り）-->
    <input type="hidden" id="hidZ_TenpoNm"  name="hidZ_TenpoNm">        <!--店舗名-->
    <input type="hidden" id="hidZ_Hacchu"   name="hidZ_Hacchu">         <!--発注分類ｺｰﾄﾞ（カンマ区切り）-->
    <input type="hidden" id="hidZ_HacchuNm" name="hidZ_HacchuNm">       <!--発注分類名-->
    <input type="hidden" id="hidZ_Misettei" name="hidZ_Misettei">       <!--未設定食材-->
    <input type="hidden" id="hidZ_DLFileName"   name="hidZ_DLFileName"> <!--DLファイル名-->    
    <input type="hidden" id="hidZ_Asshuku"      name="hidZ_Asshuku">    <!--圧縮形式-->       
</div>


<%'ｵｰﾀﾞｰﾌﾞｯｸ印刷用 %>  
<form name="frmGotoOrderBookPrint" action="../../../food/tm_order/tmr270/default.asp" target="WindowRegistTMF490" method="post">
    <input type="hidden"  name="hidP_KigyoCd" />        <!--選択企業コード（本部/店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ企業ｺｰﾄﾞ)-->
    <input type="hidden"  name="hidP_GyotaiTenpoKbn" /> <!--業態店舗区分（業態…1,店舗…2）-->
    <input type="hidden"  name="hidP_GyotaiTenpoCd" />  <!--選択業態店舗コード-->
    <input type="hidden"  name="hidP_HacchuCd" />       <!--選択発注分類コード-->
    <input type="hidden"  name="hidStartMode" value="2" />
    <%'セッションチェック用hidden項目%>
    <% Call csSessionCheck_hiddenHtml() %>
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
End Sub
%>
