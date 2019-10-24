<!-- title_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TitleLayer()
'*  機能概要    : タイトル登録画面
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xIdx
	Dim apintDisplayCount_T
	apintDisplayCount_T   = csLoadCookie("C_intDisplayCount_T",P_CON_MAXCOUNT_DEFAULT)
%>
<%'タイトル画面%>
<form name="frmTitle" id="idfrmTitle">   
<div id="divKensaku" style="width:610px" class="divKensakuFrame">     
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="18%">
		<col width="*">
	</colgroup>
	<tr>
	    <td colspan="2" class="common_search_cell_header cell_center">
	        検索条件
	    </td>	  
	</tr>
	<tr>
		<td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_field" colspan="1">
			<select id="sel_MaxCount" class="selNum3">
			<% 
			For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <%= cfCompareToSelected(apintDisplayCount_T, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>	
	<tr>
	    <td class="common_search_cell_header">
			タイトルコード
		</td>
		<td class="cell_field" nowrap colspan="2">
		    <div class="left">
	            <textarea id="idCode_Multi" name="TitleCode" rows="3" style="text-align:right; display:none; width:60px; ime-mode:disabled;"></textarea>
	            <input type="text" id="idCode_From" name="Code_From" style="text-align:right; ime-mode:disabled; width:60px;" maxlength="4">
	            <input type="hidden" id="hidCodeTmp" name="hidCodeTmp">
	        </div>
	        <div class="left">
	            <label>&nbsp～&nbsp</label>
		        <input type="text" id="idCode_To" name="Code_To" style="text-align:right; ime-mode:disabled; width:60px;" maxlength="4" disabled>
		            		    
		        <label for="rdoRange_<%=P_CON_RANGE_VALUE %>">
		            <input type="radio" name="rdoRange" id="rdoRange_<%=P_CON_RANGE_VALUE %>" value="<%=P_CON_RANGE_VALUE %>" checked >
			        値指定
			    </label>
			    
			    <label for="rdoRange_<%=P_CON_RANGE_MULTI %>">
			        <input type="radio" name="rdoRange" id="rdoRange_<%=P_CON_RANGE_MULTI %>" value="<%=P_CON_RANGE_MULTI %>">
			        複数指定
			    </label>
			    
			    <label for="rdoRange_<%=P_CON_RANGE_FRONTMATCH %>">
			        <input type="radio" name="rdoRange" id="rdoRange_<%=P_CON_RANGE_FRONTMATCH %>" value="<%=P_CON_RANGE_FRONTMATCH %>">
			        前方一致
			    </label>
			    
			    <label for="rdoRange_<%=P_CON_RANGE_FANGE %>">
			        <input type="radio" name="rdoRange" id="rdoRange_<%=P_CON_RANGE_FANGE %>" value="<%=P_CON_RANGE_FANGE %>">
			        範囲指定
			    </label>
			 </div> 
		</td>	   
	</tr>	
	<tr>
	    <td class="common_search_cell_header">
			タイトル名称
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <label>
		        &nbsp＊&nbsp
		        <input type="text" id="idTitleName" name="TitleName" class="txtName" maxlength="60" style="width:420px">
		        &nbsp＊&nbsp
		    </label>
		</td>
	</tr>
	</table>
	
	<div style="width: 100%">		
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgClear" class="img_button right" 
		 style="margin-top: 10px;"
		 alt="入力リセット" />
	</div>
</div>	
</form>
	
	<!--検索条件保存用-->
	<input type="hidden" id="hidTitle_From" />
	<input type="hidden" id="hidTitle_To" />
	<input type="hidden" id="hidTitle_Range" />
	<input type="hidden" id="hidTitle_Name" />
	
	<input type="hidden" id="hidPageHoukou" />       <!--ページ方向（Ajax受け渡し) -->
	<input type="hidden" id="hidMaxCount"   />        <!--表示件数（Ajax受け渡し) -->
	
	<!--タイトル設定レイヤーのモード(0:新規 1:更新/削除)-->
    <input type="hidden" id="hidTitleLayerMode" value="0" />	
	
	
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
    <div id="divTitleList" style="height:auto;">    
    </div>


<% End Sub %>