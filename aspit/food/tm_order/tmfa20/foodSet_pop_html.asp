<!-- foodSet_pop_html.asp -->

<%
'--------------------------------------------------
' 食材選択レイヤー
'--------------------------------------------------
%>

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_FoodSetLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 検索画面のHTMLを出力する。MAX(最終更新日)を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*  更新履歴    : Rev 15.2.20  在庫棚卸取扱区分追加 by 酒匂
'************************************************************************
	Dim xColSpan
	
	If apblnGyomuShowFlg = False Then
	    xColSpan =""
	Else
	    xColSpan ="colspan='3'"
	End If
%>


<div id="idFoodSetLayer" class="PopupWrapper common_search_background" style="width: 900px; padding:20px; text-align:left;">
<form name="frmFoodSet" id="idfrmFoodSet" action="../tmfa20/default.asp" method="POST" target="_self" onsubmit="return false">
        
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">

	<div class=divTitleBox3 align="left" style="margin-top:15px">
	    <FONT color="#FF0000">&gt;&gt;</FONT>食材選択
	</div>
	
	
	<!--検索条件-->
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px">
	<tr>
	    <td class="common_search_cell_header" style="text-align: center">
	        検索条件
	    </td>
	</tr>
	</table>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px">
	<colgroup>
		<col width="18%">
		<col width="*">
	</colgroup>
	<tr>
	    <td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_field" <% = xColSpan %>>
			<select name="selList_P" id="selList_P" style="width:50px;">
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
	<tr>
		<td class="common_search_cell_header">
			大分類名
			<input type="hidden" class="Id_SelectBox" value="idDaiBunruiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" <% = xColSpan %>>
			<select id="idDaiBunruiSelector" name="selDaiBunrui" style="width:275px">
			</select>
			<input type="hidden" id="idDaiBunruiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idDaiBunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<tr>
	    <td class="common_search_cell_header">
			<label>食材コード</label>
		</td>
		<td class="cell_field" style="padding: 3px;" <% = xColSpan %>>
		    <textarea name="FoodCode_P" id="idFoodCode_P_Multi" rows="3" style="display:none; width:115px; ime-mode:disabled;"></textarea>
		    <input type="hidden" id="hidFoodCode_P_Multi" value="">
		    
		    <input type="text" id="idFoodCode_P_From" name="FoodCode_P_From" style="ime-mode:disabled; width:123px;" maxlength="13">
		    <label>&nbsp～&nbsp</label>
		    <input type="text" id="idFoodCode_P_To" name="FoodCode_P_To" style="ime-mode:disabled; width:123px;" maxlength="13">
		    
		    <input type="radio" name="rdoFoodRange_P" id="rdoFoodRange_P_<%=P_CON_FOODRANGE_VALUE %>" value="<%=P_CON_FOODRANGE_VALUE %>" style="margin-left:44px" checked>
			    <label for="rdoFoodRange_P_<%=P_CON_FOODRANGE_VALUE %>">値指定</label>
			<input type="radio" name="rdoFoodRange_P" id="rdoFoodRange_P_<%=P_CON_FOODRANGE_MULTI %>" value="<%=P_CON_FOODRANGE_MULTI %>">
			    <label for="rdoFoodRange_P_<%=P_CON_FOODRANGE_MULTI %>">複数指定</label>
			<input type="radio" name="rdoFoodRange_P" id="rdoFoodRange_P_<%=P_CON_FOODRANGE_FRONTMATCH %>" value="<%=P_CON_FOODRANGE_FRONTMATCH %>">
			    <label for="rdoFoodRange_P_<%=P_CON_FOODRANGE_FRONTMATCH %>">前方一致</label>
			<input type="radio" name="rdoFoodRange_P" id="rdoFoodRange_P_<%=P_CON_FOODRANGE_FANGE %>" value="<%=P_CON_FOODRANGE_FANGE %>">
			    <label for="rdoFoodRange_P_<%=P_CON_FOODRANGE_FANGE %>">範囲指定</label>			    
		</td>
	</tr>
	<tr>
	    <td class="common_search_cell_header">
			<label>食材名称</label>
		</td>
		<td class="cell_field" style="padding: 3px;" <% = xColSpan %>>
		    <label>&nbsp＊&nbsp</label>
		    <input type="text" id="idFoodName_P" name="FoodName_P" style="width:350px" Maxlength="50">
		    <label>&nbsp＊&nbsp</label>
		    
		    <input type="radio" name="rdoFoodNm_P" id="rdoFoodNm_P_<%=P_CON_FOODNAME_AND %>" value="<%=P_CON_FOODNAME_AND %>" style="margin-left:19px" checked>
			    <label for="rdoFoodNm_P_<%=P_CON_FOODNAME_AND %>">AND</label>
			<input type="radio" name="rdoFoodNm_P" id="rdoFoodNm_P_<%=P_CON_FOODNAME_OR %>" value="<%=P_CON_FOODNAME_OR %>">
			    <label for="rdoFoodNm_P_<%=P_CON_FOODNAME_OR %>">OR</label>
			<input type="radio" name="rdoFoodNm_P" id="rdoFoodNm_P_<%=P_CON_FOODNAME_NOT %>" value="<%=P_CON_FOODNAME_NOT %>">
			    <label for="rdoFoodNm_P_<%=P_CON_FOODNAME_NOT %>">含まない</label>
		</td>
	</tr>
	
	<tr>
	    <td class="common_search_cell_header">
			<label>発注仕入取扱区分</label>
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <input type="radio" name="rdoFoodUse_P" id="rdoFoodUse_P_<%=P_CON_FOOD_ALL %>" value="<%=P_CON_FOOD_ALL %>" checked>
			    <label for="rdoFoodUse_P_<%=P_CON_FOOD_ALL %>">全て</label>
			<input type="radio" name="rdoFoodUse_P" id="rdoFoodUse_P_<%=P_CON_FOOD_NOW %>" value="<%=P_CON_FOOD_NOW %>">
			    <label for="rdoFoodUse_P_<%=P_CON_FOOD_NOW %>">取引中</label>
			<input type="radio" name="rdoFoodUse_P" id="rdoFoodUse_P_<%=P_CON_FOOD_FIN %>" value="<%=P_CON_FOOD_FIN %>">
			    <label for="rdoFoodUse_P_<%=P_CON_FOOD_FIN %>">取引終了</label>			
		</td>
	<% If apblnGyomuShowFlg = true Then %>
	    <td class="common_search_cell_header">
			<label>在庫棚卸取扱区分</label>
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <input type="radio" name="rdoFoodUseZaiko_P" id="rdoFoodUseZaiko_P_<%=P_CON_FOOD_ALL %>" value="<%=P_CON_FOOD_ALL %>" checked>
			    <label for="rdoFoodUseZaiko_P_<%=P_CON_FOOD_ALL %>">全て</label>
			<input type="radio" name="rdoFoodUseZaiko_P" id="rdoFoodUseZaiko_P_<%=P_CON_FOOD_NOW %>" value="<%=P_CON_FOOD_NOW %>">
			    <label for="rdoFoodUseZaiko_P_<%=P_CON_FOOD_NOW %>">取引中</label>
			<input type="radio" name="rdoFoodUseZaiko_P" id="rdoFoodUseZaiko_P_<%=P_CON_FOOD_FIN %>" value="<%=P_CON_FOOD_FIN %>">
			    <label for="rdoFoodUseZaiko_P_<%=P_CON_FOOD_FIN %>">取引終了</label>			
		</td>
    <% End If %>
	</tr>
	
	<%'■ログインユーザが「仕入先」の場合 %>
    <% If apstrComType = CON_SIIRE Then %>
	    <tr>
            <td class="common_search_cell_header">
	            <label>企業未承認</label>
            </td>
            <td class="cell_field" style="padding: 3px;" <% = xColSpan %>>
	            <input type="radio" name="rdoUnapproved_P" id="rdoUnapproved_P_<%=P_CON_UNAPPROVED_INCLUDE_NOT %>" value="<%=P_CON_UNAPPROVED_INCLUDE_NOT %>" checked>
	                <label for="rdoUnapproved_P_<%=P_CON_UNAPPROVED_INCLUDE_NOT %>">含まない</label>
	            <input type="radio" name="rdoUnapproved_P" id="rdoUnapproved_P_<%=P_CON_UNAPPROVED_INCLUDE %>" value="<%=P_CON_UNAPPROVED_INCLUDE %>">
	                <label for="rdoUnapproved_P_<%=P_CON_UNAPPROVED_INCLUDE %>">含む</label>
            </td>
        </tr>
    <% End If %>
    
    <tr>
	    <td class="common_search_cell_header">
			<label>最終更新日</label>
		</td>
		<td class="cell_field" style="padding: 3px;" <% = xColSpan %>>
		<div class="left">
		    <!-- 年 -->
		    <%'管理者 %>
	        <% If apstrComType_sub = CON_ASPIT Then %>
	            <input type="text" id="idLastUpdateYear" name="selLastUpdateYear" value='<%=apUpdateYear%>' onchange="afGetYoubi_U();" style="text-align:right; width:38px; ime-mode: disabled; vertical-align:middle;" maxlength="4"> 年    
		    <% Else %>    
    		
		    <%'管理者以外 %>  
	        <select id="idLastUpdateYear" name="selLastUpdateYear" class="selNum4" onchange="afGetYoubi_U();">
                <option value="0"></option>
                <% Call csMakeNumberListStep(apUpdateYear - 2, apUpdateYear, 1, 4, Cstr(apUpdateYear), Null, false) %>
	        </select> 年
    		 <% End If %>
    		 
		    <!--月-->
		    <select id="idLastUpdateMonth" name="selLastUpdateMonth" class="selNum2" onchange="afGetYoubi_U();">
		        <option value="0"></option>
		        <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apUpdateMonth, 2), Null, false) %>
		    </select> 月
    		
		    <!--日-->
		    <select id="idLastUpdateDay" name="selLastUpdateDay" class="selNum2" onchange="afGetYoubi_U();">
		        <option value="0"></option>
		        <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apUpdateDay, 2), Null, false) %>
		    </select> 日
            
            <!--曜日-->
		    <font id="idLastUpdateYoubi"></font>&nbsp;
    			
		    <!-- カレンダー -->
	        <img id="idCalenderLastUpdate" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				    onclick="csSetCalender('idLastUpdateYear', 'idLastUpdateMonth', 'idLastUpdateDay', '最終更新日', '', afGetYoubi_U, '<%= Cint(apUpdateYear) - 1 %>','<%= Cint(apUpdateYear)%>', 200, 100);">												
		</div>
		<input type="button" class="right" value="指定無し" name=btnSearchblank  style="cursor: pointer;" onclick="asClearLastUpdateDate();">			
		</td>
	</tr>
	<% If apblnGyomuShowFlg = true Then %>
    <tr>
	    <td class="common_search_cell_header">
			<label>ｵｰﾀﾞｰﾌﾞｯｸ登録状況</label>
		</td>
		<td class="cell_field" style="padding: 3px;" <% = xColSpan %>>
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_ALL %>" value="<%=P_CON_STATUS_ALL %>" checked>
			    <label for="rdoStatus_P_<%=P_CON_STATUS_ALL %>">全て</label>
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_CONFIGURED %>" value="<%=P_CON_STATUS_CONFIGURED %>">
			    <label for="rdoStatus_P_<%=P_CON_STATUS_CONFIGURED %>">設定済</label>
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_ORDER_NO %>" value="<%=P_CON_STATUS_ORDER_NO %>">
			    <label for="rdoStatus_P_<%=P_CON_STATUS_ORDER_NO %>">発注未設定</label>
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_STOCK_NO %>" value="<%=P_CON_STATUS_STOCK_NO %>">
			    <label for="rdoStatus_P_<%=P_CON_STATUS_STOCK_NO %>">在庫未設定</label>
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_NONE %>" value="<%=P_CON_STATUS_NONE %>">
			    <label for="rdoStatus_P_<%=P_CON_STATUS_NONE %>">未設定</label>
		</td>
	</tr>
	<% Else %>
	<tr>
	    <td class="common_search_cell_header">
			<label>ｵｰﾀﾞｰﾌﾞｯｸ登録状況</label>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_ALL %>" value="<%=P_CON_STATUS_ALL %>" checked>
			    <label for="rdoStatus_P_<%=P_CON_STATUS_ALL %>">全て</label>
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_CONFIGURED %>" value="<%=P_CON_STATUS_CONFIGURED %>">
			    <label for="rdoStatus_P_<%=P_CON_STATUS_CONFIGURED %>">設定済</label>			
			<input type="radio" name="rdoStatus_P" id="rdoStatus_P_<%=P_CON_STATUS_NONE %>" value="<%=P_CON_STATUS_NONE %>">
			    <label for="rdoStatus_P_<%=P_CON_STATUS_NONE %>">未設定</label>
		</td>
	</tr>
    <% End If %>
	
	</table></form>
	
	<!-- 検索ボタン -->
	<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" name="imgSearch" alt="検索" class="img_right img_button" style="margin-left:20px; margin-right:20px; margin-top:5px;">
	
	<!-- クリアボタン -->
	<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" name="imgClear" alt="クリア" class="img_right img_button" style="margin-top:5px;  margin-bottom:5px">
	
	
	<input type="hidden" name="hidFoodCodeTmp"  id="hidFoodCodeTmp">   

	<!----------------------------------------------->
	<!--初回検索フラグ-->
	<input type="hidden" id="hidFirstSearchFlg" value="0" />	
	<!----------------------------------------------->
	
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
    <div id="divFoodList" style="height:auto;">
    </div>
</div>



<% End Sub %>