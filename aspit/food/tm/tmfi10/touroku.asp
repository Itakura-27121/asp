<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名: touroku.asp
'*  機能概要　: 登録画面
'*  備考　　　:
'*  更新履歴　: Rev11.6.10 新規作成 by 田坂
'************************************************************************

'************************************************************************
'*	関数名	  : asMakehtml_Touroku 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asMakehtml_Touroku()
%>
<div id="divTouroku" class="PopupWrapper divTouroku">
    <div class="common_search_div_title">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;">分析グループ登録</div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    	<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" id="imgRegistration" alt="登録" class="img_right img_button">
    </div>
    <table class="tbl_radius tbl_shadow tablewidth">
        <tr>
            <td class="common_search_result_nodata insertcheck error_massage" colspan="3"></td>
            <td><br></td>
        </tr>
        <tr>
        	<td class="sub_cell_header cell_center">分析グループコード</td>
        	<td class="sub_cell_field">
        	    <input type="text" id="txt_Touroku_AnalysisGroupCode" name="txt_Touroku_AnalysisGroupCode" class="txtNum4" value="" maxlength="4">
    		</td>
        	<td class="sub_cell_header cell_center">分析グループ名称</td>
        	<td class="sub_cell_field" colspan="2">
        	    <input type="text" id="txt_Touroku_AnalysisGroupName" name="txt_Touroku_AnalysisGroupName" class="txt_left txtAnalysisGroupNamewidth" value="" maxlength="50">
    		</td>
        </tr>
    </table>
</div>
<%
End Sub
%>
