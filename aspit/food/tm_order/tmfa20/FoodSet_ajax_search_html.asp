<!-- FoodSet_ajax_search_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_FoodList()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FoodList()
'*  機能概要    : 食材リスト表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*              : Rev 14.2.6   全選択・全解除ﾎﾞﾀﾝ作成 by 原田
'************************************************************************
	Dim xIdx
	Dim xIdy
	Dim xPage				'現在ページ
	Dim xPageMax_P			'総ページ数
	Dim xstrSelectKey		'対象行のキー項目(カンマ区切り)
	Dim xblnNextBtn			'次ページボタン制御用
	Dim xblnBackBtn			'前ページボタン制御用      
	Dim xSentakuChecked     '選択のチェック選択用
	Dim xCsvFood            '食材CD(コンマ区切りのデータ)
		
	'agintListCnt_P         '表示件数
	'agintRcdNumber_P       '開始レコード
	'apFoodCount 		    '総データ数
	'apFoodTbl()	        '食材リスト配列
	 
	Dim aparrDisplayCount(6)	'-- 表示件数セレクト
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100   
	    
	' 現在ページ
	xPage = agintRcdNumber_P/agintListCnt_P + 1
	
	' 総ページ数
	xPageMax_P = (apFoodCount + agintListCnt_P - 1) \ agintListCnt_P
	
	'ページ判定処理
	Select Case apintResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xblnNextBtn="display:none;"
		xblnBackBtn="display:none;"
	Case BUTTON_BACK
	'最後のページのときの処理
		xblnNextBtn="display:none;"
		xblnBackBtn=""
	Case BUTTON_BOTH
	'途中のページのときの処理
		xblnNextBtn=""
		xblnBackBtn=""
	Case BUTTON_NEXT
	'最初のページのときの処理
		xblnNextBtn=""
		xblnBackBtn="display:none;"
	End Select
%>

<table>
    <!-- 全選択ボタン -->
    <td><img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgAllCheck" alt="全選択" class="img_button img_left" onclick="asMeisaiAllCheck_sub(true)">	</td>
    <!-- 全選択解除ボタン -->
    <td><img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgNoAllCheck" alt="全選択解除" class="img_button img_left" onclick="asMeisaiAllCheck_sub(false)"></td>
</table>

<div id="divPageButtons" style="margin-top:5px;">
	<table style="width:720px;">
	<colgroup>
	    <col width="180px"> <!--設定ボタン-->
		<col width="100px"> <!--最初へ-->
		<col width="80px">  <!--前へ-->
		<col width="200px"> <!--ページセレクト-->
		<col width="80px">  <!--次へ-->
		<col width="100px"> <!--最後へ-->
	</colgroup>
	<tr>
	    <td class="cell_right">
	        <!-- 複数食材の場合「選択」ボタン表示 --> <!--Rev 14.2.6 画像差し替え-->
            <img src="<%= G_CON_IMG_BTN_REFLECTION_SELECT %>" id="imgCheck" alt="設定" class="img_button" style="margin-right:36px; display:none" onclick="asSetFood2()">
	    </td>
        <td class="cell_right">
			<img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage_P" alt="先頭ページに戻る" style="<%= xblnBackBtn%>"></td>
		<td class="cell_center">
			<img src="<%= G_CON_IMG_BTN_PAGE_PREV %>" class="img_button" name="imgPrevPage_P" alt="前ページに戻る" style="<%= xblnBackBtn%>"></td>
		<td class="cell_center">
			<select id="selPage" name="selPage" onchange="$('input[name=hidRcdNumber_P]').val((this.value)*<%= agintListCnt_P%>); asFoodSearch(<%= P_CON_PAGE_DIRECT %>);">
<%
				For xIdx = 1 To xPageMax_P
					xstrSelected = ""
					If xIdx = CLng(xPage) Then	
						xstrSelected = "selected"
					End If
%>			
					<option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
<%
				Next
%>			
			</select> / <%=xPageMax_P%>ページ&nbsp（<%= apFoodCount %>件）</td>
		<td class="cell_center">
			<img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage_P" alt="次ページに進む" style="<%=xblnNextBtn%>"></td>
		<td class="cell_left">
			<img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage_P" alt="最終ページに進む" style="<%=xblnNextBtn%>"></td>
	</tr>
</table>
</div>

<div id="idDisplayFoodList" style="margin-top:5px">
    <table id="idFoodSearchArea_MeisaiTable_C" class="tbl_radius tbl_shadow tbl_border" style="width:860px;">
	    <!-- 単一食材の場合 -->
	    <% If agintMethod = P_CON_METHOD_SINGLE Then %>
	        <colgroup>
		        <col width="15%"><!--食材コード-->
		        <col>            <!--食材名称-->
		        <col width="8%"><!--選択-->
	        </colgroup>

	        <tr>
		        <td class="common_search_cell_header cell_center">食材コード </td>
		        <td class="common_search_cell_header cell_center">食材名称   </td>
		        <td class="common_search_cell_header cell_center">選択       </td>
	        </tr>
	    <!-- 複数食材の場合 -->
        <% Else %>
            <colgroup>
                <col width="5%"><!--選択-->
		        <col width="15%"><!--食材コード-->
		        <col>            <!--食材名称-->
	        </colgroup>
            <tr>
                <td class="common_search_cell_header cell_center">選択       </td>
		        <td class="common_search_cell_header cell_center">食材コード </td>
		        <td class="common_search_cell_header cell_center">食材名称   </td>
	        </tr>
        <% End If %>
        
        
	    <!-- データ部 -->
	    <% If apFoodCount <> 0 Then %>
            <% For xIdx = 0 To ubound(apFoodTbl,2) %>
	            <tr>
	                <!-- 単一食材の場合 -->
	                <% If agintMethod = P_CON_METHOD_SINGLE Then %>
	                    <td class="cell_field" align="right"><%= apFoodTbl(P_CON_COL_FOOD_CD,xIdx) %></td>   <!--食材コード-->
	                    <td class="cell_field" align="left"><%= apFoodTbl(P_CON_COL_FOOD_NM,xIdx) %></td>    <!--食材名称-->
	                    <td class="cell_field" align="center"><img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" name="imgCheck" alt="選択" class="img_button" onclick="asSetFood('<%= apFoodTbl(P_CON_COL_FOOD_CD,xIdx) %>','<%= apFoodTbl(P_CON_COL_FOOD_NM,xIdx) %>')"></td>        	               
		            <!-- 複数食材の場合 -->
		            <% Else %>
		                <td class="cell_field" align="center"><input type="checkbox" id="chkCheck_<% = xIdx %>" name="chkCheck"
		                <% If Request("hidChkFoodCd") <> "" Then 
		                       For xIdy = 0 To Ubound(xChkFoodList)
		                           If xChkFoodList(xIdy) = apFoodTbl(P_CON_COL_FOOD_CD,xIdx) Then
		                               Response.Write("checked")
		                               Exit For
		                           End If
		                       Next
		                   End If %>></td>      
		                <td class="cell_field" align="right"><%= apFoodTbl(P_CON_COL_FOOD_CD,xIdx) %></td>   <!--食材コード-->
	                    <td class="cell_field" align="left"><%= apFoodTbl(P_CON_COL_FOOD_NM,xIdx) %></td>   <!--食材名称-->
		            <% End If %>
                </tr>
                <input type="hidden" id="hidFoodCd_<%= xIdx %>"    value="<%= apFoodTbl(P_CON_COL_FOOD_CD,xIdx) %>">
                <input type="hidden" id="hidFoodName_<%= xIdx %>"  value="<%= apFoodTbl(P_CON_COL_FOOD_NM,xIdx) %>">
	        <% Next %>
	     <% End If %>

    </table>
    <input type="hidden"  name="hidRcdNumber_P"   value="<%= agintRcdNumber_P %>">  <!--検索開始位置-->
    <input type="hidden"  name="hidHyojiKensu_P"  value="<%= agintListCnt_P %>">    <!--表示件数-->
    <input type="hidden"  name="hidMaxpage_P"     value="<%= xPageMax_P %>">        <!--総ページ数-->
    <input type="hidden"  name="hidRcdCnt_P"      value="<%= apFoodCount %>">       <!--総レコード数-->
</div>

<%
End Sub
%>
