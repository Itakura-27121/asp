<!-- meisai_ajax_search_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*              : Rev 19.11.7  No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************

'検索条件部
Call asCreateHtml_Meisai_Search_Jyoken()
		
'明細表示部
Call asCreateHtml_Meisai_Search_Main()

End Sub
%>

<%
Sub asCreateHtml_Meisai_Search_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Jyoken()
'*  機能概要    : 検索条件表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
	Dim xDate
	
	If agstrLastUpdateDate <> "0/00/00 00:00:00" Then
    	xDate = Year(agstrLastUpdateDate) & "年" & Month(agstrLastUpdateDate) & "月" & Day(agstrLastUpdateDate) & "日 (" & WeekDayName(Weekday(agstrLastUpdateDate), True) & ")"
    Else xDate = "指定なし"
    End If
    
	%>
	<div id="idDisplayJyoken" class="divKensakuFrame" style="width:800px; margin-bottom:8px">
		<table style="width:100%;">
		<colgroup>
			<col width="9%" />
			<col width="3%" />
			<col width="26%" />
			<col width="7%" />
			<col width="3%" />
			<col width="30%" />
		</colgroup>
		
		<% If apstrComType = CON_SIIRE Then %>
		    <!-- 企業名 -->
		    <tr>
			    <td class="cell_left">企業名</td>
			    <td class="cell_center">：</td>
			    <td class="cell_left"><%= apstrKigyoNm %></td>
			    <td></td>
			    <td></td>
			    <td></td>
		    </tr>
		<% End If %>
		<tr>
		    <!-- 食材コード -->
			<td class="cell_left">食材コード</td>
			<td class="cell_center">：</td>
			<td class="cell_left"><%= apstrSelectFoodCd_Sub %></td>
			<!-- 食材名称 -->
			<td class="cell_left">食材名称</td>
			<td class="cell_center">：</td>
			<td class="cell_left"><%= apstrSelectFoodNm_Sub %></td>
		</tr>

		<tr>
		    <!-- 業態名 -->
			<td class="cell_left">業態名</td>
			<td class="cell_center">：</td>
			<td class="cell_left"><%= apstrGyotaiNm %></td>
						
			<!-- 店舗名 -->
			<td class="cell_left">店舗名</td>
			<td class="cell_center">：</td>
			<td class="cell_left"><%= apstrTenpoNm %></td>
		</tr>
		
		<!-- 使用業務区分 -->
	    <tr>
		    <td class="cell_left">使用業務区分</td>
		    <td class="cell_center">：</td>
		    <td class="cell_left"><%= apintGyomuNm %></td>
		    <td></td>
		    <td></td>
		    <td></td>
	    </tr>
		</table>
	</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*              : Rev 19.11.7  No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xblnNextBtn			'次ページボタン制御用
	Dim xblnBackBtn			'前ページボタン制御用      
	Dim xSentakuChecked     '選択のチェック選択用
	Dim xCsvHacchuCode      '表示中の発注分類コードCD(カンマ区切りのデータ)
	Dim xCsvKeyCode         '表示中のキーコード(カンマ区切りのデータ)
	Dim xYuusen             '優先順位
	Dim xYuusenDis          '優先順位の非活性用
	Dim xSeigyo             'ｵｰﾀﾞｰﾌﾞｯｸ制御で利用
	Dim xBgColor
	Dim xClass
	
	Dim aparrDisplayCount(6)	'-- 表示件数セレクト
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100   
	    
	' 現在ページ
	xPage = agintRcdNum/agintListCnt + 1
	
	' 総ページ数
	xPageMax = (apMeisaiCount + agintListCnt - 1) \ agintListCnt
	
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
<!--処理中の食材単位を表示-->
<% Select Case apintTouroku
    Case P_CON_METHOD_SINGLE
        %><span><font style="color:Red"><b>一食材更新処理中</b></font></span><%
    Case P_CON_METHOD_MULTI_INSERT
        %><span><font style="color:Red"><b>複数食材追加処理中</b></font></span><%
    Case P_CON_METHOD_MULTI_DELETE
        %><span><font style="color:Red"><b>複数食材削除処理中</b></font></span><%
   End Select
%>    

<% If apintTouroku <> P_CON_METHOD_MULTI_DELETE Then %>
<!--色設定部-->
<table width="auto" class="tbl_radius tbl_shadow tbl_border" style="margin-top:5px; margin-bottom:8px;">	
	<tr>
	    <td class="common_search_cell_header" style="text-align: center" nowrap>
	        色設定
	    </td>
	    <td class="cell_field" nowrap>
	    	<input type="radio" name="rdoChangeColor" id="idChangeC_<%= P_CON_CHANGE_COLOR_OFF %>" value="<%= P_CON_CHANGE_COLOR_OFF %>" checked>
	            <label for="idChangeC_<%= P_CON_CHANGE_COLOR_OFF %>">しない</label>
	        <input type="radio" name="rdoChangeColor" id="idChangeC_<%= P_CON_CHANGE_COLOR_ON %>" value="<%= P_CON_CHANGE_COLOR_ON %>" >
	            <label for="idChangeC_<%= P_CON_CHANGE_COLOR_ON %>">する</label>
	    </td>	    
	    <td class="common_search_cell_header" id="tdColor1" style="text-align:center; display:none" nowrap>
	        表示色
	    </td>
	    <td class="cell_field" id="tdColor2" style="display:none" nowrap>
	    	<input type="radio" name="rdoColor" id="idColorS_<%= P_CON_COLOR_NONE %>" value="<%= P_CON_COLOR_NONE %>" checked>
	            <label for="idColorS_<%= P_CON_COLOR_NONE %>">色設定解除</label>
	        
	        <!--　表示色テーブルの分だけ追加 -->
	        <% For xIdx = 0 To ubound(ColorTbl,2) %>
	           
	        <input type="radio" name="rdoColor" id="idColorS_<%= ColorTbl(0,xIdx) %>" value="<%= ColorTbl(0,xIdx) %>" style="margin-left:10px;">
			    <label id="idColorL_<%= ColorTbl(0,xIdx) %>" for="idColorS_<%= ColorTbl(0,xIdx) %>" style="background-color:<%= ColorTbl(1,xIdx) %>; border:1px black solid;">&nbsp&nbsp&nbsp&nbsp</label>
			    <input type="hidden" value="<%= ColorTbl(0,xIdx) %>" />
			<% Next	%>
			
	    </td>
	</tr>
</table>
<script>
$(function(){
    //表示順のラジオボタン変更時処理
    $("input[name=rdoChangeColor]").change(asChangeColorChange);
})
</script>
<% End If %>

<!--ページ切替部-->
<div id="divPatternPageButtons" style="margin-top:5px">     
	<table style="width:880px;">
	<colgroup>
		<col width="90">    <!--全選択-->
		<col width="90">    <!--全選択解除-->
		<col width="50">    <!--最初へ-->
		<col width="50">    <!--前へ-->
		<col width="auto">  <!--ページセレクト-->
		<col width="50">    <!--次へ-->
		<col width="50">    <!--最後へ-->
		<col width="auto">  <!--件数セレクト-->
		<col width="90">    <!--選択分/未選択分-->
		<col width="90">    <!--全項目表示-->
	</colgroup>	
	<tr>
		<td class="cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" name="imgAllCheck" alt="全選択" class="img_button"></td>
		<td class="cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" name="imgNoAllCheck" alt="全選択解除" class="img_button"></td>
        <td class="cell_right">
			<img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage" alt="先頭ページに戻る" style="<%= xblnBackBtn%>"></td>
		<td class="cell_center">
			<img src="<%= G_CON_IMG_BTN_PAGE_PREV %>" class="img_button" name="imgPrevPage" alt="前ページに戻る" style="<%= xblnBackBtn%>"></td>
		
	    <!--ページ切替-->
		<td class="cell_center">
			<select id="selPage" name="selPage" onchange="$('#hidRcdNum').val((this.value)*$('#selKensu').val()); asMeisaiSearch('<%= P_CON_PAGE_DIRECT %>','<%= P_CON_PROCESS_PAGE %>');">
                <% For xIdx = 1 To xPageMax
					xstrSelected = ""
					If xIdx = CLng(xPage) Then	
						xstrSelected = "selected"
					End If %>			
					<option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
                <% Next%>   
			</select> / <%=xPageMax%>ページ&nbsp（<%= apMeisaiCount %>件）</td>
	    
	    <!--次へ-->
		<td class="cell_center">
			<img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage" alt="次ページに進む" style="<%=xblnNextBtn%>"></td>
	    
	    <!--最終ページへ-->
		<td class="cell_left">
			<img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage" alt="最終ページに進む" style="<%=xblnNextBtn%>"></td>
		
		<!--件数切替-->
		<td class="cell_center">
			<select id="selKensu" name="selHyojiKensu" onchange="asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_PAGE %>');">
                <% For xIdx = 0 To Ubound(aparrDisplayCount)
					xstrSelected = ""
					If CInt(agintListCnt) = CInt(aparrDisplayCount(xIdx)) Then
						xstrSelected = "selected"
				    End If %>
                    <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
                <% Next%>
			</select>&nbsp;件表示</td>
		
		<!--選択分/未選択分-->
		<td class="cell_center" id="idCheakSelect">
			<img src="<%= P_CON_IMG_SELECT_PART %>"  class="img_button" name="imgCheakSelect" alt="選択分"></td>
		<td class="cell_center" id="idNoCheakSelect" style="display:none">
			<img src="<%= P_CON_IMG_NO_SELECT_PART %>"  class="img_button" name="imgNoCheakSelect" alt="未選択分"></td>
		
		<!--全件-->
		<td class="cell_center">
			<img src="<%= P_CON_IMG_ALL_PART %>" class="img_button" name="imgAllSelect" alt="全件"></td>
	</tr>
</table>
</div>

<!--明細表示部-->
<div id="idDisplayMeisai" style="margin-top:5px">	
    <table class="tbl_radius tbl_shadow tbl_border" style="width:auto">	    
	    <!-- ヘッダ部 -->
	    <tr>
	        <% If Not apintOrder = P_CON_ORDER_CHIKU Then %>
		        <td class="common_search_cell_header cell_center" nowrap style="width:132px">業態名</td>
		    <% Else %>
		        <td class="common_search_cell_header cell_center" nowrap style="width:132px">地区名</td>
		    <% End If %>
		    
		    <% If apintTenpoChk = "true" Then %>
		        <td class="common_search_cell_header cell_center" nowrap style="width:202px">店舗名</td>
		    <% End If %>
		    
		    <td class="common_search_cell_header cell_center" nowrap style="width:108px">発注分類コード</td>	
		    <td class="common_search_cell_header cell_center" nowrap style="width:144px">発注分類名</td>	
		    <td class="common_search_cell_header cell_center" nowrap style="min-width:180px" >使用開始日～使用終了日</td>
		    <td class="common_search_cell_header cell_center" nowrap style="min-width:110px">使用業務区分</td>	
		    
		    <% If apintTouroku = P_CON_METHOD_MULTI_INSERT Then %>
    		    <td class="common_search_cell_header cell_center" nowrap style="width:62px">追加件数</td>
    		<% ElseIf apintTouroku = P_CON_METHOD_MULTI_DELETE Then %>
    		    <td class="common_search_cell_header cell_center" nowrap style="width:62px">削除件数</td>
    		<% End If %>
    		
		    <td class="common_search_cell_header cell_center" nowrap style="width:38px">選択</td>	
		    <% If apintTouroku = P_CON_METHOD_SINGLE Then %>
		        <td class="common_search_cell_header cell_center" nowrap style="width:77px">優先順位</td>	
		        <td class="common_search_cell_header cell_center" nowrap style="min-width:70px">
		            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBEndDay')">取扱終了日
		            </span>
		        </td>	
		    <% End If %>
	    </tr>

	    <!-- データ部 -->
	    <%
	    If apMeisaiCount <> 0 Then	    
	        For xIdx = 0 To ubound(apMeisaiTbl,2)
	            xCheckDisa = ""
                xYuusenDis = ""
                        
		        '選択
	            If apMeisaiTbl(P_CON_MEISAI_SENTAKU,xIdx) = "0" Then
		            xSentakuChecked = ""
		            xYuusen         = ""
	            Else
		            xSentakuChecked = " checked "
		            xYuusen         = apMeisaiTbl(P_CON_MEISAI_YUUSEN,xIdx)
		            If xYuusen = "9999" Then xYuusen = ""
	            End If
		        
	            '優先順位の非活性	          	            
	            If apstrComType = CON_SIIRE Then
	            '■仕入先の場合
	                If CInt(apMeisaiTbl(P_CON_MEISAI_YUUSENZYUNI,xIdx)) = 1 Then
	                    xYuusenDis = ""
	                Else	                    	                    
	                    xYuusenDis = "disabled=disabled"         
	                End If	                	               
	            End If	           
                %>
                                		    
                <%'OB制御                       
                '■オーダブック制御
                If (apstrComType = CON_TENPO OR apstrComType = CON_SIIRE) Then
                    '単一の場合
                    If apintTouroku = P_CON_METHOD_SINGLE Then
                        'ログインユーザが「店舗」でオーダーブック制御区分が1(1:削除のみ可)の場合
                        If (apstrComType = CON_TENPO AND apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "1")  Then                            
                            xYuusenDis = "disabled=disabled"
                            If xSentakuChecked = "" Then
                                xCheckDisa = "disabled"
                            End If
                        'ログインユーザが「店舗」でオーダーブック制御区分が0,1以外(全て不可)の場合
                        ElseIf (apstrComType = CON_TENPO AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "0" AND Not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "1")  Then
                            xCheckDisa = "disabled"
                            xYuusenDis = "disabled=disabled"
                        'ログインユーザが「仕入先」でオーダーブック制御区分が1(1:追加のみ可)の場合
                        ElseIf (apstrComType = CON_SIIRE AND apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "1" AND xSentakuChecked = " checked ") Then
                            xCheckDisa = "disabled"
                        'ログインユーザが「仕入先」でオーダーブック制御区分が0,1以外(全て不可)の場合
                        ElseIf (apstrComType = CON_SIIRE AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "0" AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "1") Then
                            xCheckDisa = "disabled"
                            xYuusenDis = "disabled=disabled"
                        Else
                            xCheckDisa = ""
                        End If
                    
                    '複数追加の場合
                    ElseIf apintTouroku = P_CON_METHOD_MULTI_INSERT Then
                        'ログインユーザが「店舗」でオーダーブック制御区分が0以外(削除のみ可,全て不可)の場合
                        If (apstrComType = CON_TENPO AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "0")  Then
                            xCheckDisa = "disabled"                
                        'ログインユーザが「仕入先」でオーダーブック制御区分が0,1以外(全て不可)の場合
                        ElseIf (apstrComType = CON_SIIRE AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "0" AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "1") Then
                            xCheckDisa = "disabled"
                        Else
                            xCheckDisa = ""
                        End If
                    '複数削除の場合
                    ElseIf apintTouroku = P_CON_METHOD_MULTI_DELETE Then
                        'ログインユーザが「店舗」でオーダーブック制御区分が0,1以外(全て不可)の場合
                        If (apstrComType = CON_TENPO AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "0" AND Not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "1")  Then
                            xCheckDisa = "disabled"
                        'ログインユーザが「仕入先」でオーダーブック制御区分が0以外(追加のみ可,全て不可)の場合
                        ElseIf (apstrComType = CON_SIIRE AND not apMeisaiTbl(P_CON_MEISAI_OEDERBOOK,xIdx) = "0") Then
                            xCheckDisa = "disabled"
                        Else
                            xCheckDisa = ""
                        End If
                    End IF
                End If
                
                'OBメンテ区分                
                If apstrComType = CON_SIIRE Then
                '仕入先ﾛｸﾞｲﾝ時
                    If xIntOB_Siire <> 1 AND xIntOB_Siire <> 2 Then
                    '(１：制限無し、２：制限あり)以外
                        xCheckDisa = "disabled"
                        xYuusenDis = "disabled=disabled"
                    ElseIf xIntOB_Siire = 1 Then
                    '制限無し(=0)の場合
                        xCheckDisa = ""
                        xYuusenDis = ""
                    End If
                End If
                %>
                
                <!--取扱終了日が過ぎている場合は背景色をグレーにする(単一の場合のみ)-->
                <%
                xBgColor = ""
	            xClass   = "cell_field" 
                If apintTouroku = P_CON_METHOD_SINGLE Then 
	                If apMeisaiTbl(P_CON_MEISAI_USE_ENDDAY,xIdx) < LEFT(agstrSysDate,10) Then
	                    xBgColor = "style='background-color:DarkGray; border:1px black solid; border-color:lightgray; padding: 5px' nowrap"
	                    xClass   = ""	                
	                End If
	            End If
	            %>	                
                <tr>
                    <!--業態or地区名-->
                    <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                        <%= apMeisaiTbl(P_CON_MEISAI_GYOTAICHIKU_NM,xIdx) %>
                    </td>	                
	                <% If apintTenpoChk = "true" Then %>
	                    <!--店舗名-->
                        <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto"> 
                            <%= apMeisaiTbl(P_CON_MEISAI_TENPO_NM,xIdx) %>
                        </td>
                    <% End If %>	                
	                <!--発注分類コード-->
                    <td class="<%=xClass%>" align="right" <%=xBgColor%> style="width:auto">
                        <%= apMeisaiTbl(P_CON_MEISAI_HACCHU_CD,xIdx) %>
                    </td>
                    <!--発注分類名称-->
                    <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                        <%= apMeisaiTbl(P_CON_MEISAI_HACCHU_NM,xIdx) %>
                    </td>	                
                    <!--使用開始日～使用終了日-->
                    <% If (apMeisaiTbl(P_CON_MEISAI_STARTDAY, xIdx) = "0000/00/00") AND (apMeisaiTbl(P_CON_MEISAI_ENDDAY, xIdx) = "9999/99/99") Then %>
                        <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                            設定無し
                        </td>    	                
                    <% ElseIf apMeisaiTbl(P_CON_MEISAI_STARTDAY, xIdx) = "0000/00/00" Then %>
                        <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                            ～ <%= apMeisaiTbl(P_CON_MEISAI_ENDDAY, xIdx) %>
                        </td>    	                
                    <% ElseIf apMeisaiTbl(P_CON_MEISAI_ENDDAY, xIdx) = "9999/99/99" Then %>
                        <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                            <%= apMeisaiTbl(P_CON_MEISAI_STARTDAY, xIdx) %> ～
                        </td>    	                
                    <% Else %>
                        <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                            <%= apMeisaiTbl(P_CON_MEISAI_STARTDAY, xIdx) %> ～ <%= apMeisaiTbl(P_CON_MEISAI_ENDDAY, xIdx) %>
                        </td>
                    <% End If %>
                    <!--使用業務区分-->
                    <td class="<%=xClass%>" align="left" <%=xBgColor%> style="width:auto">
                    <% If apMeisaiTbl(P_CON_MEISAI_GYOMU_CD,xIdx) = "0" Then %> 
                        発注・在庫で使用
                    <% ElseIf apMeisaiTbl(P_CON_MEISAI_GYOMU_CD,xIdx) = "1" Then %>
                        発注でのみ使用
                    <% ElseIf apMeisaiTbl(P_CON_MEISAI_GYOMU_CD,xIdx) = "2" Then %>
                        在庫でのみ使用
                    <% Else %>
                        ERROR
                    <% End If %>
                    </td>       
	                
                    <% If Not apintTouroku = P_CON_METHOD_SINGLE Then %>
                        <!--件数-->
		                <td class="<%=xClass%>" align="right" <%=xBgColor%> style="width:auto">
		                    <%= apMeisaiTbl(P_CON_MEISAI_COUNT,xIdx) %>
		                </td>
		            <% End If %>
    		        <!--選択-->
                    <td class="<%=xClass%>" align="center" <%=xBgColor%> style="width:auto"> 
                        <input type="checkbox" name="chkSelection" id="chkSelection_<%= xIdx %>" value="1" <%= xSentakuChecked %> <%=xCheckDisa %>> 
                    </td>    		        
		            <% If apintTouroku = P_CON_METHOD_SINGLE Then %>
		                <!--優先順位-->
		                <td class="<%=xClass%>" align="center" <%=xBgColor%> style="width:auto"> 
		                    <input type="text" id="txtPriority_<%= xIdx %>" value="<%= xYuusen %>" style="HEIGHT: 20px; WIDTH: 73px; ime-mode: disabled; text-align:right" maxlength="4" <%= xYuusenDis %>> 
		                </td>
		                <!--取扱終了日-->
		                <td class="<%=xClass%> cell_center" align="left" <%=xBgColor%> style="width:auto">
		                    <% If apMeisaiTbl(P_CON_MEISAI_USE_ENDDAY,xIdx) <> "9999/99/99" Then %>
		                        <%= apMeisaiTbl(P_CON_MEISAI_USE_ENDDAY,xIdx) %>
		                    <% End If %>
		                </td>
		            <% End If %>
	            </tr>

	            <!--カンマ区切りのデータへ-->
	            <% If xIdx > 0 Then
	                xCsvKeyCode     = xCsvKeyCode & ","
                    xCsvHacchuCode  = xCsvHacchuCode & ","
                    xCsvGyotaiTenpo = xCsvGyotaiTenpo & ","
                    xCsvCheck       = xCsvCheck & ","
                    xCsvYuusen      = xCsvYuusen & ","
    	            
                    '単一食材の場合、食材コード格納
                    If apintTouroku = P_CON_METHOD_SINGLE Then
                        xCsvFoodCode    = xCsvFoodCode & ","
                    End If
                End If %>
                
                <%   
                   xCsvKeyCode     = xCsvKeyCode  & apMeisaiTbl(P_CON_MEISAI_KEYCD, xIdx)
	               xCsvHacchuCode  = xCsvHacchuCode  & apMeisaiTbl(P_CON_MEISAI_HACCHU_CD,xIdx)
	               xCsvGyotaiTenpo = xCsvGyotaiTenpo  & apMeisaiTbl(P_CON_MEISAI_GYOTAITENPO_FLG,xIdx)
	               xCsvCheck       = xCsvCheck  & apMeisaiTbl(P_CON_MEISAI_SENTAKU,xIdx)
	               xCsvYuusen      = xCsvYuusen  & apMeisaiTbl(P_CON_MEISAI_YUUSEN, xIdx) 
    		       
	               If apintTouroku = P_CON_METHOD_SINGLE Then
                        xCsvFoodCode    = xCsvFoodCode  & apMeisaiTbl(P_CON_MEISAI_FOOD_CD, xIdx)
                   End If
                %>
	        <% Next%>
	     <% End If %>

    </table>
    <input type="hidden" id="hidTourokuBefore"  value="<%= apintTouroku %>">                        <!--明細生成時の登録方法-->
    <input type="hidden" id="hidRcdNum"      name="hidRcdNum"       value="<%= agintRcdNum %>">     <!--検索開始位置-->
    <input type="hidden" id="hidMaxpage"     name="hidMaxpage"      value="<%= xPageMax %>">        <!--総ページ数-->
    <input type="hidden" id="hidMeisaiCount" name="hidMeisaiCount"  value="<%= apMeisaiCount %>">   <!--総レコード数-->
    <input type="hidden" id="hidPageIndex"     value="<%= xPage%>">                                 <!--現ページ-->
    <input type="hidden"  name="hidHyojiKensu"  value="<%= agintListCnt%>">                         <!--表示件数-->    
    <input type="hidden" id="hidCsvKeyCode"     value="<%= xCsvKeyCode %>">                         <!--ワーク更新用のKEYCD-->
    <input type="hidden" id="hidCsvHacchuCode"  value="<%= xCsvHacchuCode %>">                      <!--ワーク更新用の発注分類CD-->
    <input type="hidden" id="hidCsvFoodCode"    value="<%= xCsvFoodCode %>">                        <!--ワーク更新用の食材CD-->
    <input type="hidden" id="hidCsvGyotaiTenpo" value="<%= xCsvGyotaiTenpo %>">                     <!--ワーク更新用の業態店舗区分-->    
    <input type="hidden" id="hidCsvCheck"       value="<%= xCsvCheck %>">                           <!--ワーク更新フラグ取得用の選択状態（初期値）-->
    <input type="hidden" id="hidCsvYuusen"      value="<%= xCsvYuusen %>">                          <!--ワーク更新フラグ取得用の優先順位（初期値）-->
    <input type="hidden" id="hidTime"　　　　　 value="<%= agstrSysDate %>">             　　　　　 <!--ワーク更新・削除用の作成日時-->
</div>

<%
End Sub
%>
