<!-- kensaku_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 検索画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366 by メーダーヴィ
'************************************************************************
	Dim xIdx
	Dim apstrYear
	Dim apstrMonth
	Dim apstrDay	
	
	apstrYear	    = Year(apstrStartUpDateTime)
	apstrMonth 	    = Month(apstrStartUpDateTime)
    apstrDay	    = Day(apstrStartUpDateTime)
%>
<% If apblnConst_DebugMode = true Then%>
▼情報表示部DIV▼<br>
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
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:900px">
<form name="frmJyoken" id="idFrmJyoken" action="../tmfa20/default.asp" method="POST" target="_self" onsubmit="return false">

    <!-- 表示条件 -->
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="18%">
		<col width="*">
	</colgroup>
	
	<tr>
	    <td class="common_search_cell_header" colspan="2" style="text-align: center">
	        表示条件
	    </td>
	</tr>
	<tr>
	    <td class="common_search_cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBhouhou')">登録方法</span>
		</td>
	    <td class="cell_field">
			<input type="radio" name="rdoMethod" id="rdoMethod_<%=P_CON_METHOD_SINGLE %>"       value="<%=P_CON_METHOD_SINGLE %>" checked >  <label for="rdoMethod_<%=P_CON_METHOD_SINGLE %>">一食材</label>
			<input type="radio" name="rdoMethod" id="rdoMethod_<%=P_CON_METHOD_MULTI_INSERT %>" value="<%=P_CON_METHOD_MULTI_INSERT %>">    <label for="rdoMethod_<%=P_CON_METHOD_MULTI_INSERT %>">複数食材追加</label>
			<input type="radio" name="rdoMethod" id="rdoMethod_<%=P_CON_METHOD_MULTI_DELETE %>" value="<%=P_CON_METHOD_MULTI_DELETE %>">    <label for="rdoMethod_<%=P_CON_METHOD_MULTI_DELETE %>">複数食材削除</label>
		</td>
    </tr>
    <tr>
	    <td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_field">
			<select name="selList" id="idselList" style="width:50px;">
			    <option value="5">5</option>
			    <option value="10">10</option>
			    <option value="15" selected>15</option>
			    <option value="20">20</option>
			    <option value="25">25</option>
			    <option value="50">50</option>
			    <option value="100">100</option>
			</select>
			&nbsp&nbsp 件
		</td>
	</tr>
	
	<%'■店舗ﾛｸﾞｲﾝ時は検索項目非表示 %>
    <% If Not apstrComType = CON_TENPO Then %>
	<tr>
		<td class="common_search_cell_header">
			表示順
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoOrder" id="rdoOrder_<%=P_CON_ORDER_GYOTAI %>" value="<%=P_CON_ORDER_GYOTAI %>" checked><label for="rdoOrder_<%=P_CON_ORDER_GYOTAI %>">業態</label>
			<input type="radio" name="rdoOrder" id="rdoOeder_<%=P_CON_ORDER_CHIKU %>" value="<%=P_CON_ORDER_CHIKU %>"><label for="rdoOeder_<%=P_CON_ORDER_CHIKU %>">地区</label>
			<input type="radio" name="rdoOrder" id="rdoOeder_<%=P_CON_ORDER_TENPO %>" value="<%=P_CON_ORDER_TENPO %>"><label for="rdoOeder_<%=P_CON_ORDER_TENPO %>">店舗</label>
		</td>
	</tr>
	<% End If %>
	</table>
    
    <!-- 食材検索 -->
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px">
	<colgroup>
		<col width="18%">
		<col width="*">
	</colgroup>
	<tr>
	    <td class="common_search_cell_header" colspan="2" style="text-align: center">
	        食材検索
	    </td>
	</tr>
	<tr>
	    <td class="cell_header_search" >
			<label  class="img_button" name="ShokuzaiShitei_Label">食材指定</label>
			<img class="img_button" src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" name="imgShokuzaiShitei" width="20px" height="20px" style="vertical-align: middle;">
		</td>
		<td class="cell_field">
		    <div class="left" style="padding-top:5px">
		        <% If apstrFoodName <> "" Then %>
		            <label id="idFoodName"><%= apstrShokuzaiCd %>：<%= apstrFoodName %></label>
		        <% Else %>
		            <label id="idFoodName"></label>
		        <% End If %>		        
		    </div>
		    <img class="img_button right" src="<%=G_CON_IMG_BTN_SUB_CLEAR%>" name="imgFoodClear" id="idimgFoodClear">
		</td>
	</tr>
	</table>
	
	<!-- 企業側検索条件 -->
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px">
	<colgroup>
	    <%'■店舗ﾛｸﾞｲﾝ時は検索項目非表示 %>
        <% If Not apstrComType = CON_TENPO Then %>
		    <col width="18%">
		    <col width="30%">
		    <col width="18%">
		    <col width="30%">
		<% Else %>
		    <col width="18%">
		    <col width=*>
		<% End If %>
	</colgroup>
	<tr>
	    <td class="common_search_cell_header" colspan="4" style="text-align: center">
	        企業側検索条件
	    </td>
	</tr>
	
	<%'■ログインユーザが「仕入先」の場合 %>
    <% If apstrComType = CON_SIIRE Then %>
        <tr>
            <td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
			    企業名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		        <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
		        <input type="hidden" class="LayerTop" value="" />
		        <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field" colspan="3" style="padding: 3px;">
			    <select id="idKigyoSelector" name="selKigyo" style="width:300px" onclick="asFoodClear2(this.value)" onchange="asFoodClear3(this.value)">
			    </select>
			    <input type="hidden" id="idKigyoSelector_InitValue"     value="<%= apstrKigyoCd %>">
			    <input type="hidden" id="idKigyoSelector_FlagNoSelect"  value="0">
			    <input type="hidden" id="idKigyoSelector_ValueType"     value="0">
		    </td>
	    </tr>
	<% End If %>
    
    <%'■店舗ﾛｸﾞｲﾝ時は検索項目非表示 %>
    <% If Not apstrComType = CON_TENPO Then %>
    <tr>
	    <td class="common_search_cell_header" >
	        検索条件
	    </td>
	    <td class="cell_field" colspan="3">
		    <input type="checkbox" name="chkJoken_<%=P_CON_CHECK_GYOTAI %>" id="chkJoken_<%=P_CON_CHECK_GYOTAI %>" onclick="asChangeJoken(<%=P_CON_CHECK_GYOTAI %>);">
		        <label style="margin-left:20px" for="chkJoken_<%=P_CON_CHECK_GYOTAI %>">業態</label>
            <input type="checkbox" name="chkJoken_<%=P_CON_CHECK_TENPO %>"  id="chkJoken_<%=P_CON_CHECK_TENPO %>"  onclick="asChangeJoken(<%=P_CON_CHECK_TENPO %>);" style="margin-left:360px">
                <label style="margin-left:20px" for="chkJoken_<%=P_CON_CHECK_TENPO %>">店舗</label>
	    </td>
    </tr>

    <tr>
		<td class="common_search_cell_header">
			業態名
		</td>
		<td class="cell_field" style="padding: 3px;">
            <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="5" disabled multiple>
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
            <%End If %>
        </td>

	    <% If apstrComType = CON_SIIRE Then %>
            <td id="idTenpoSearch_Shiiresaki" class="cell_header_search" nowrap>
        <% Else %>
            <td id="idTenpoSearch" class="cell_header_search" nowrap>
	    <% End If %>
	    
			<label id="idSearch_Label">店舗</label>
			<img id="idSearch_Glass" src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	        <input type="hidden" class="LayerTop" value="" />
	        <input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
	        <select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" disabled multiple>
	        </select>
	        <input type="hidden" id="idTenpoSelector_InitValue" value="<%= 0 %>">
	        <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
	        <input type="hidden" id="idTenpoSelector_FlagTenpoTanka"    value="9">
	        <input type="hidden" id="idTenpoSelector_FlagHacchuBunrui"  value="0">
	        <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
	        <input type="hidden" id="idTenpoSelector_FlagKeepSelected"  value="0">
	        <%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>
        </td>
	</tr>
	<% End If %>
	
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
	   
	<tr>
	    <td class="common_search_cell_header">
			<label>発注分類コード</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <textarea name="HacchuCode" id="idHacchuCode_Multi" rows="3" style="text-align:right; display:none; width:70px; ime-mode:disabled;"></textarea>
		    <input type="hidden" id="hidHacchuCode_Multi" value="">
		    
		    <input type="text" id="idHacchuCode_From" name="HacchuCode_From" style="text-align:right; ime-mode:disabled; width:60px;" maxlength="4">
		    <label>&nbsp～&nbsp</label>
		    <input type="text" id="idHacchuCode_To" name="HacchuCode_To" style="text-align:right; ime-mode:disabled; width:60px;" maxlength="4">
		    
		    <input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_VALUE %>" value="<%=P_CON_HACCHURANGE_VALUE %>" checked>
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_VALUE %>">値指定</label>
			<input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_MULTI %>" value="<%=P_CON_HACCHURANGE_MULTI %>">
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_MULTI %>">複数指定</label>
			<input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_FRONTMATCH %>" value="<%=P_CON_HACCHURANGE_FRONTMATCH %>">
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_FRONTMATCH %>">前方一致</label>
			<input type="radio" name="rdoHacchuRange" id="rdoHacchuRange_<%=P_CON_HACCHURANGE_FANGE %>" value="<%=P_CON_HACCHURANGE_FANGE %>">
			    <label for="rdoHacchuRange_<%=P_CON_HACCHURANGE_FANGE %>">範囲指定</label>
			    
		</td>
	</tr>
	
	<tr>    <!-- 発注分類名 -->
	    <td class="common_search_cell_header">
			<label>発注分類名</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <label>&nbsp＊&nbsp</label>
		    <input type="text" id="idHacchuName" name="HacchuName" style="width:250px" Maxlength=20>
		    <label>&nbsp＊&nbsp</label>
		</td>
	</tr>
	
	<tr>
	    <td class="common_search_cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBKijunbi_Hacchu')">基準日</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		<div class="left">
		    <!-- 年 -->
	        <%'管理者 %>
	        <% If apstrComType_sub = CON_ASPIT Then %>
	            <input type="text" id="idRecordYear" name="selRecordYear" value='<%=apstrYear%>' onchange="afGetYoubi_R();" style="width:38px; ime-mode: disabled; vertical-align:middle;" maxlength="4"> 年    
		    <% Else %>    
    		
		    <%'管理者以外 %>  
	        <select id="idRecordYear" name="selRecordYear" class="selNum4" onchange="afGetYoubi_R();">
                <option value="0"></option>
                <% Call csMakeNumberListStep(apstrYear - 2, apstrYear + 2, 1, 4, Cstr(apstrYear), Null, false) %>
            </select> 年
    		 <% End If %>
    		
		    <!--月-->
		    <select id="idRecordMonth" name="selRecordMonth" class="selNum2" onchange="afGetYoubi_R();">
		        <option value="0"></option>
		        <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apstrMonth, 2), Null, false) %>
		    </select> 月
    		
		    <!--日-->
		    <select id="idRecordDay" name="idRecordDay" class="selNum2" onchange="afGetYoubi_R();">
		        <option value="0"></option>
		        <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apstrDay, 2), Null, false) %>
		    </select> 日
            
            <!--曜日-->
		    <font id="idRecordYoubi"></font>&nbsp;
    		
		    <!-- カレンダー -->
	        <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				    onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', afGetYoubi_R, '<%= apstrYear - 2%>', '<%= apstrYear + 1%>', 200, 100);">														
		</div>
		<input type="button" class="right" value="指定無し" name="btnSearchblank" style="cursor: pointer;" onclick="asClearRecordDate();">	
		</td>
	</tr>  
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
	
	<%'個別画面用hidden項目 %>
	<input type="hidden" id="hidTouroku">                                           <!--選択した登録方法-->
	<input type="hidden" name="hidHacchuCodeTmp"    id="hidHacchuCodeTmp">          <!--発注分類コード退避用-->	
	<input type="hidden" id="hidSentaku_Flg"    value='<%= P_CON_SELECT_ALL %>'>    <!--明細選択フラグ 1...全件/2...選択分/3...未選択分 -->
	
	<input type="hidden" id="hidCsvYuusen_After">                                   <!--ワーク更新用の優先順位-->
    <input type="hidden" id="hidCsvCheck_After">                                    <!--ワーク更新用の選択状態-->
    <input type="hidden" id="hidView_Flg">                                          <!--明細表示非表示フラグ-->
    <input type="hidden" id="hidWK_Flg">                                            <!--明細変更フラグ -->
	<input type="hidden" id="hidM_Flg">                                             <!--マスタ更新フラグ -->
	<input type="hidden" id="hidWKRe_Flg">                                          <!--明細検索（作成）フラグ -->
	<input type="hidden" id="hidPast_Flg">                                          <!--明細表示フラグ -->
	<input type="hidden" id="hidCommentFlg" value="false">                          <!-- 一回でも検索を実行したかどうか -->
	
	<%'--検索条件表示用 %>
	<input type="hidden" id="hidKigyoNm">               <!--選択企業名称-->	
	<input type="hidden" id="hidGyotaiNm">              <!--選択業態名称-->
	<input type="hidden" id="hidTenpoNm">               <!--選択店舗名称-->
	<input type="hidden" id="hidSelectFoodCDSub" value="<%= apstrShokuzaiCd %>">       <!--選択食コード（２件以上略）-->
	<input type="hidden" id="hidSelectFoodNMSub" value="<%= apstrFoodName %>">         <!--選択食材名（２件以上略）-->
	<input type="hidden" name="hidSelectFoodCD"     id="hidSelectFoodCD" value="<%= apstrShokuzaiCd %>">        <!--選択食材コード-->
	<input type="hidden" name="hidSelectFoodNM"     id="hidSelectFoodNM" value="<%= apstrFoodName %>">          <!--選択食材名称-->
	<input type="hidden" id="hidSelectFoodCD_Sub">        <!--選択食材コード-->
	<input type="hidden" id="hidSelectFoodNM_Sub">        <!--選択食材名称-->
</form>
<br><br>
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
<!--【tmfa20】▼明細表示部DIV▼-->
<div id="divMeisai" style="height:auto;">
</div>

<%
End Sub

'--------↓↓↓----------デバッグモード用-------------------------------

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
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
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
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
