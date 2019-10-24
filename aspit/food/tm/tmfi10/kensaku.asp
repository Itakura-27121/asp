<!-- kensaku.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: kensaku.asp
'*  機能概要　: 検索画面
'*  備考　　　:
'*  更新履歴　: Rev11.6.10 新規作成 by 田坂
'************************************************************************

Sub asMakehtml_Kensaku()
'************************************************************************
'*	関数名	  : asMakehtml_Kensaku 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
%>
<div id="divKensaku" class="PopupWrapper divKensaku common_search_background">
    <div class="common_search_div_title">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;">分析グループ登録</div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    	<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" alt="更新" class="img_right img_button">
    	<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="imgSubDelete" alt="削除" class="img_right img_button">
    </div>

    <table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth">
        <tr>
            <td class="common_search_result_nodata updatecheck error_massage" colspan="4"></td>
        </tr>
        <tr>
        	<td class="sub_cell_header cell_center">分析グループコード</td>
        	<td class="sub_cell_field cell_right lblAnalysisGroupCodewidth" id="txt_Kensaku_AnalysisGroupCode"></td>
        	<td class="sub_cell_header cell_center">分析グループ名称</td>
        	<td class="sub_cell_field">
        	    <input type="text" id="txt_Kensaku_AnalysisGroupName" name="txt_Kensaku_AnalysisGroupName" class="txt_left txtAnalysisGroupNamewidth" maxlength="50">
        	    <input type="hidden" id="hid_Kensaku_AnalysisGroupName" name="hid_Kensaku_AnalysisGroupName">
    		</td>
        </tr>
    </table>
        
    <div id="divKensakuJouken" class="Kensaku">
        <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
            <tr>
            	<td class="sub_cell_header common_search_cell_title" colspan="4">検 索 条 件</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">表示件数</td>
        		<td class="sub_cell_field">
        			<select class="selNum2" id="selDisplayCount">
        			    <option value="5">5</option>
        			    <option value="10">10</option>
        			    <option value="15">15</option>
        			    <option value="20">20</option>
        			    <option value="25">25</option>
        			</select>件
        		</td>
        		<td class="sub_cell_header">表示順</td>
        		<td class="sub_cell_field">
        			<input type="radio" name="rdoSortOrder" id="rdoSortOrder_1" value="1">
        			<label for="rdoSortOrder_1">業態CD</label>
        			<input type="radio" name="rdoSortOrder" id="rdoSortOrder_2" value="2">
        			<label for="rdoSortOrder_2">地区CD</label>
        			<input type="radio" name="rdoSortOrder" id="rdoSortOrder_3" value="3">
        			<label for="rdoSortOrder_3">店舗CD</label>
        		</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">業態CD</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txtNum4 ClearTarget" id="txtCategoryCode_From" name="txtCategoryCode_From" value="" maxlength="4"> ～
            	    <input type="text" class="txtNum4 ClearTarget txtDisabled " id="txtCategoryCode_To" name="txtCategoryCode_To" value="" maxlength="4" disabled>
        			<input type="radio" class="Search_Condition_rdo_Code" name="rdoCategoryCode" id="rdoCategoryCode_1" value="1">
        			<label for="rdoCategoryCode_1">値指定</label>
        			<input type="radio" class="Search_Condition_rdo_Code" name="rdoCategoryCode" id="rdoCategoryCode_2" value="2">
        			<label for="rdoCategoryCode_2">範囲指定</label>
        		</td>
            </tr>
            <tr>
            	<td class="sub_cell_header">業態名称</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txt_left ClearTarget" id="txtCategoryName" name="txtCategoryName" value="" maxlength="20">
        			<input type="radio" name="rdoCategoryName" id="rdoCategoryName_1" value="1">
        			<label for="rdoCategoryName_1">曖昧</label>
        			<input type="radio" name="rdoCategoryName" id="rdoCategoryName_2" value="2">
        			<label for="rdoCategoryName_2">完全一致</label>
        			<input type="radio" name="rdoCategoryName" id="rdoCategoryName_3" value="3">
        			<label for="rdoCategoryName_3">前方一致</label>
        			<input type="radio" name="rdoCategoryName" id="rdoCategoryName_4" value="4">
        			<label for="rdoCategoryName_4">後方一致</label>
        		</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">地区CD</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txtNum4 ClearTarget" id="txtAreaCode_From" name="txtAreaCode_From" value="" maxlength="4"> ～
            	    <input type="text" class="txtNum4 ClearTarget txtDisabled" id="txtAreaCode_To" name="txtAreaCode_To" value="" maxlength="4" disabled>
        			<input type="radio" class="Search_Condition_rdo_Code" name="rdoAreaCode" id="rdoAreaCode_1" value="1">
        			<label for="rdoAreaCode_1">値指定</label>
        			<input type="radio" class="Search_Condition_rdo_Code" name="rdoAreaCode" id="rdoAreaCode_2" value="2">
        			<label for="rdoAreaCode_2">範囲指定</label>
        		</td>
            </tr>
            <tr>
            	<td class="sub_cell_header">地区名称</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txt_left ClearTarget" id="txtAreaName" name="txtAreaName" value="" maxlength="20">
        			<input type="radio" name="rdoAreaName" id="rdoAreaName_1" value="1">
        			<label for="rdoAreaName_1">曖昧</label>
        			<input type="radio" name="rdoAreaName" id="rdoAreaName_2" value="2">
        			<label for="rdoAreaName_2">完全一致</label>
        			<input type="radio" name="rdoAreaName" id="rdoAreaName_3" value="3">
        			<label for="rdoAreaName_3">前方一致</label>
        			<input type="radio" name="rdoAreaName" id="rdoAreaName_4" value="4">
        			<label for="rdoAreaName_4">後方一致</label>
        		</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">店舗CD</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txtNum4 ClearTarget" id="txtStoreCode_From" name="txtStoreCode_From" value="" maxlength="4"> ～
            	    <input type="text" class="txtNum4 ClearTarget txtDisabled" id="txtStoreCode_To" name="txtStoreCode_To" value="" maxlength="4" disabled>
        			<input type="radio" class="Search_Condition_rdo_Code" name="rdoStoreCode" id="rdoStoreCode_1" value="1">
        			<label for="rdoStoreCode_1">値指定</label>
        			<input type="radio" class="Search_Condition_rdo_Code" name="rdoStoreCode" id="rdoStoreCode_2" value="2">
        			<label for="rdoStoreCode_2">範囲指定</label>
        		</td>
            </tr>
            <tr>
            	<td class="sub_cell_header">店舗名称</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txt_left ClearTarget" id="txtStoreName" name="txtStoreName" value="" maxlength="50">
        			<input type="radio" name="rdoStoreName" id="rdoStoreName_1" value="1">
        			<label for="rdoStoreName_1">曖昧</label>
        			<input type="radio" name="rdoStoreName" id="rdoStoreName_2" value="2">
        			<label for="rdoStoreName_2">完全一致</label>
        			<input type="radio" name="rdoStoreName" id="rdoStoreName_3" value="3">
        			<label for="rdoStoreName_3">前方一致</label>
        			<input type="radio" name="rdoStoreName" id="rdoStoreName_4" value="4">
        			<label for="rdoStoreName_4">後方一致</label>
        		</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">坪数</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txtNum5 ClearTarget" id="txtFloorSpace_From" name="txtFloorSpace_From" value="" maxlength="5"> ～
            	    <input type="text" class="txtNum5 ClearTarget" id="txtFloorSpace_To" name="txtFloorSpace_To" value="" maxlength="5">
        		</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">席数</td>
            	<td class="sub_cell_field" colspan="3">
            	    <input type="text" class="txtNum5 ClearTarget" id="txtSeats_From" name="txtSeats_From" value="" maxlength="5"> ～
            	    <input type="text" class="txtNum5 ClearTarget" id="txtSeats_To" name="txtSeats_To" value="" maxlength="5">
        		</td>
            </tr>
            <tr>
        		<td class="sub_cell_header">設定店舗</td>
            	<td class="sub_cell_field" colspan="3">
        			<input type="radio" name="rdoSetStore" id="rdoSetStore_1" value="1">
        			<label for="rdoSetStore_1">選択済</label>
        			<input type="radio" name="rdoSetStore" id="rdoSetStore_2" value="2">
        			<label for="rdoSetStore_2">未選択</label>
        			<input type="radio" name="rdoSetStore" id="rdoSetStore_3" value="3">
        			<label for="rdoSetStore_3">全て</label>
        		</td>
            </tr>
        </table>
        <br>
        <div id="search_tempo_divButtonBlock">
        	<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSearch" alt="検索" class="img_right img_button">
        	<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgClear" alt="クリア" class="img_right img_button">
        </div>
    </div>
    
    <div id="divKensakuKekka" class="Kensaku">
        <div id="KensakuKekkaTenpo">
            <input type="hidden" class="hid_CheckedCode" id="hid_CheckedCode" name="hid_CheckedCode" value="">
            <input type="hidden" id="hid_DeleteCode" name="hid_DeleteCode" value="">
        </div>
    </div>
</div>
<%
End Sub
%>
