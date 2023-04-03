<!-- meisai_ajax_serch_html.asp -->

<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : copy_ajax_search_html.asp
'*  機能概要    : 検索画面の処理
'*  備考        : 
'*  更新履歴    : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
<%

Sub asCreateHtml_Copy_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy_Search()
'*  機能概要    : 複写元・複写先の検索結果表示HTML
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************

    '複写元表示
    Call asCreateHtml_Copy_Search_From()
    
    '矢印・全選択ボタン・全選択解除ボタン表示
    Call asCreateHtml_Copy_Serch_Opt()
    
    '複写先表示
    Call asCreateHtml_Copy_Search_To()

End Sub
%>

<%
Sub asCreateHtml_Copy_Search_From()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy_Search_From()
'*  機能概要    : 複写元表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
    <div>
	    <Table class="tbl_radius tbl_shadow tbl_border" style="width:800px;">
		    <colgroup>
			    <col width="22%" />
			    <col width="41%" />
			    <col width="22%" />
			    <col width="20%" />
		    </colgroup>
		    <tr>
			    <td class="common_search_cell_header cell_center" colspan="4">複写元</td>
		    </tr>
		    <tr>
			    <td class="common_search_cell_header"><%= cfIIf(apintUnit_From = P_CON_UNIT_FROM_GYOTAI, "業態名", "店舗名") %></td>
			    <td class="cell_field"><%= agFromTbl(P_CON_COL_GYOTAITENPO_NM_FROM, 0) %></td>
			    <td class="common_search_cell_header" rowspan ="4" >現行登録件数</td>
			    
			    <!--登録件数が0件の場合は赤字で描画-->
			    <% If Cint(agFromTbl(P_CON_COL_SUM_FROM, 0)) = 0 Then %>
			        <td class="cell_field cell_center" id="idSum_From" rowspan ="4" ><Font color="red"><%= agFromTbl(P_CON_COL_SUM_FROM, 0) %></Font></td>
			    <% Else %>
			        <td class="cell_field cell_center" id="idSum_From" rowspan ="4" ><%= agFromTbl(P_CON_COL_SUM_FROM, 0) %></td>
			    <% End If %>
		    </tr>
		    <tr>
			    <td class="common_search_cell_header cell_left">発注分類</td>
			    <td class="cell_field"><%= agFromTbl(P_CON_COL_HACCHU_NM_FROM, 0) %></td>
		    </tr>
		    <tr>
			    <td class="common_search_cell_header cell_left">利用期間</td>
			    <!-- 利用期間 -->
                <% If (agFromTbl(P_CON_COL_STARTDAY_FROM, 0) = "0000/00/00") AND (agFromTbl(P_CON_COL_ENDDAY_FROM, 0) = "9999/99/99") Then %>
	                <td class="cell_field" align="left">設定無し</td>
	                
	            <% ElseIf agFromTbl(P_CON_COL_STARTDAY_FROM, 0) = "0000/00/00" Then %>
	                <td class="cell_field" align="left">～ <%= agFromTbl(P_CON_COL_ENDDAY_FROM, 0) %></td>
	                
	            <% ElseIf agFromTbl(P_CON_COL_ENDDAY_FROM, 0) = "9999/99/99" Then %>
	                <td class="cell_field" align="left"><%= agFromTbl(P_CON_COL_STARTDAY_FROM, 0) %> ～</td>
	                
	            <% Else %>
	                <td class="cell_field" align="left"><%= agFromTbl(P_CON_COL_STARTDAY_FROM, 0) %> ～ <%= agFromTbl(P_CON_COL_ENDDAY_FROM, 0) %></td>
                <% End If %>
		    </tr>
		    <tr>
			    <td class="common_search_cell_header cell_left">使用業務区分</td>
			    <td class="cell_field"><%= apintGyomuNm %></td>
		    </tr>
		</table>
	</div><br />
	
    <input type="hidden"  name="hidGyotaiTenpo_From" id="hidGyotaiTenpo_From" value ="<%= agFromTbl(P_CON_COL_CODE_FROM, 0) %>"> <!--業態・店舗CD(FROM)-->
	<input type="hidden"  name="hidHacchu_From"      id="hidHacchu_From" value ="<%= agFromTbl(P_CON_COL_HACCHU_CD_FROM, 0) %>"> <!--発注分類CD(FROM)-->
	<input type="hidden"  name="hidUnit_From"        id="hidUnit_From" value ="<%= apintUnit_From %>">                           <!--発注分類設定単位(FROM)-->
	
	<script>	    
	    //コマンドボタン表示（確認）
	    //※複写元の件数が0以外の場合、確認ボタン表示
	    if ($("#idSum_From").text() != 0) {
	        $("img[name=imgCmdCheck]").css("display", "block");
	    }
	    else {
	        $("img[name=imgCmdCheck]").css("display", "none");
	    }    
    </script>

<%
End Sub
%>


<%
Sub asCreateHtml_Copy_Serch_Opt()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy_Serch_Opt()
'*  機能概要    : 矢印・全選択ボタン・全選択解除ボタン表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 19.5.31  【保守対応】誤記訂正 by tamura
'************************************************************************
%>
    <div>
        <!-- 下矢印画像 -->
        <table>
        <tr>
            <td rowspan="2">
                <img name="imgShita" src="<%= P_CON_IMG_IMG_SHITA%>" style="margin-left:260px">
            </td class="cell_field">
            <td style="padding-left:20px" valign="bottom">
                <span style="color:Red">※複写により、複写元と複写先の登録食材は同一になります</span>
                <br>
            </td>   
        </tr>
        <tr>
            <td style="padding-left:20px;">
                <span style="color:Red;">&nbsp&nbsp（複写元に存在しない食材は、複写先のオーダーブックから削除されます）</span>
            </td>
        </tr>
        </table>
        	    
	    <table style="width:250px;">
	    <colgroup>
	        <col width="50px">  <!--空白-->
		    <col width="100px"> <!--全選択-->
		    <col width="100px"> <!--全選択-->
	    </colgroup>
	    <tr>
	        <td>&nbsp</td>
		    <td class="cell_center">
		        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" name="imgAllCheck" alt="全選択" class="img_button">
		    </td>
		    <td class="cell_center">
		        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" name="imgNoAllCheck" alt="全選択解除" class="img_button">
			</td>
	    </tr>
	    </table>
	</div><br>

<%
End Sub
%>

<%
Sub asCreateHtml_Copy_Search_To()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy_Search_To()
'*  機能概要    : 複写先表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 17.3.16  No.16_103 同一店舗名称の場合OBマスタが複写できない件の改善 by 力久
'************************************************************************
Dim xIdx
%>
<table cellpadding="0">
<tr><td>
    <div>
     <table class="tbl_radius tbl_shadow tbl_border" style="width:800; white-space:nowrap;">
	    <!-- ヘッダ部 -->
	    <tr>
		    <td class="common_search_cell_header cell_center" colspan="7" id="hukushaHead">複写先</td></tr>
		<tr>
            <%If apintUnit_To = P_CON_UNIT_FROM_TENPO Then %>
		        <td class="common_search_cell_header cell_center">店舗コード</td>
            <%End If %>
		    <td class="common_search_cell_header cell_center"><%= cfIIf(apintUnit_To = P_CON_UNIT_FROM_GYOTAI, "業態名", "店舗名") %></td>
		    <td class="common_search_cell_header cell_center">発注分類コード    </td>	
		    <td class="common_search_cell_header cell_center">発注分類名        </td>	
		    <td class="common_search_cell_header cell_center">利用期間          </td>
		    <td class="common_search_cell_header cell_center">現行登録件数      </td>
		    <td class="common_search_cell_header cell_center" name="nameHide">複写選択</td>			    
	    </tr>

	    <!-- データ部 -->
	    <%
	    If agToCount <> 0 Then
            For xIdx = 0 To agToCount-1
    	    %>
    	        <!-- 複写元と同じデータの場合は表示しない -->
    	        <% If Not (CLng(agToTbl(P_CON_COL_CODE_TO, xIdx)) = CLng(agFromTbl(P_CON_COL_CODE_FROM, 0)) _
    	            AND Cint(agToTbl(P_CON_COL_HACCHU_CD_TO, xIdx)) = Cint(agFromTbl(P_CON_COL_HACCHU_CD_FROM, 0))) Then %>
                    <tr id="tr_<%= xIdx %>" name="nameTR">
                        <%If apintUnit_To = P_CON_UNIT_FROM_TENPO Then %>
		                    <td class="cell_field" align="right" ><%cwStr(agToTbl(P_CON_COL_CODE_TO, xIdx)) %></td>
                        <%End If %>
                        <td class="cell_field" align="left" ><%= agToTbl(P_CON_COL_GYOTAITENPO_NM_TO, xIdx) %></td>
                        <td class="cell_field" align="right" ><%= agToTbl(P_CON_COL_HACCHU_CD_TO, xIdx) %></td>
                        <td class="cell_field" align="left" ><%= agToTbl(P_CON_COL_HACCHU_NM_TO, xIdx) %></td>
                        
                        <!-- 利用期間 -->
                        <% If (agToTbl(P_CON_COL_STARTDAY_TO, xIdx) = "0000/00/00") AND (agToTbl(P_CON_COL_ENDDAY_TO, xIdx) = "9999/99/99") Then %>
			                <td class="cell_field" align="left">設定無し</td>
			                
			            <% ElseIf agToTbl(P_CON_COL_STARTDAY_TO, xIdx) = "0000/00/00" Then %>
			                <td class="cell_field" align="left">～ <%= agToTbl(P_CON_COL_ENDDAY_TO, xIdx) %></td>
			                
			            <% ElseIf agToTbl(P_CON_COL_ENDDAY_TO, xIdx) = "9999/99/99" Then %>
			                <td class="cell_field" align="left"><%= agToTbl(P_CON_COL_STARTDAY_TO, xIdx) %> ～</td>
			                
			            <% Else %>
			                <td class="cell_field" align="left"><%= agToTbl(P_CON_COL_STARTDAY_TO, xIdx) %> ～ <%= agToTbl(P_CON_COL_ENDDAY_TO, xIdx) %></td>
                        <% End If %>
                        
                        <!--登録件数が0件の場合は赤字で描画-->
			            <% If Cint(agToTbl(P_CON_COL_SUM_TO, xIdx)) = 0 Then %>
			                <td class="cell_field" align="center"><Font color="red"><%= agToTbl(P_CON_COL_SUM_TO, xIdx) %></Font></td>
			            <% Else %>
			                <td class="cell_field" align="center"><%= agToTbl(P_CON_COL_SUM_TO, xIdx) %></td>
			            <% End If %>  
			            
			            <td class="cell_field" name="nameHide" align="center"><input type="checkbox" name="chkCopy" id="chkCopy_<%= xIdx %>"></td>                     
	                </tr>
	             <% End If %>
	             
	             <input type="hidden"  name="hidGyotaiTenpo_To" id="hidGyotaiTenpo_To_<%= xIdx %>" value ="<%= agToTbl(P_CON_COL_CODE_TO, xIdx) %>">          <!--業態・店舗CD(TO)-->
	             <input type="hidden"  name="hidHacchu_To"      id="hidHacchu_To_<%= xIdx %>"      value ="<%= agToTbl(P_CON_COL_HACCHU_CD_TO, xIdx) %>">     <!--発注分類CD(TO)-->

	         <% Next %>
	     <% End If %>
        </table>
        </div>
        </td>               
</tr></table>
    <input type="hidden"  name="hidToCount_sub" id="hidToCount_sub" value="<%= agToCount %>">       <!--総レコード数-->
    <input type="hidden"  name="hidToCount" id="hidToCount" value="<%= ubound(agToTbl,2) %>">       <!--総レコード数-->
    <input type="hidden"  name="hidUnit_To" id="hidUnit_To" value="<%= apintUnit_To %>">   <!--発注分類設定単位(To)-->
<%
End Sub
%>

