<!-- copy_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Copy()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy()
'*  機能概要    : 複写画面HTML
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
    Dim objBASP
	Dim xGyotaiTenpo
	Dim xHacchu
	Dim xKigyo
	Dim xShowFlg
	
	'引継値を取得 
    Set objBASP  = Server.CreateObject("BASP21")
    xGyotaiTenpo = cfRequestToCStrWithBASP("hidCopyGyotaiTenpo", objBASP)
    xHacchu      = cfRequestToCStrWithBASP("hidCopyHacchu", objBASP)   
    xKigyo       = cfRequestToCStrWithBASP("hidCopyKigyo", objBASP)    
    xShowFlg     = cfRequestToCStrWithBASP("hidShowFlg", objBASP)
    
    Set objBASP = Nothing
    
	Dim apstrYear
	Dim apstrMonth
	Dim apstrDay	
	    
	apstrYear	    = Year(apstrStartUpDateTime)
	apstrMonth 	    = Month(apstrStartUpDateTime)
    apstrDay	    = Day(apstrStartUpDateTime)
    
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	
	If cfConnectDatabase = False Then
		Response.End
	End If
	 
    If apstrComType = CON_SIIRE Then                
        Call afOrderBookCheck3(xKigyo)
    ENd If
    
    '--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase    
	
    If apOBMente <> 1 AND apOBMente <> 2 Then
        Call asHTML2()
        %>
        
        <script type="text/javascript">
        <!--
        $(function(){
            // コマンドボタンの表示制御
            $("img[name=imgCmdSearch]").css("display", "none");
	    })
	    -->
	    </script>
	    <%
    Else
        Call asHTML1(xGyotaiTenpo,xHacchu,xKigyo,apstrYear,apstrMonth,apstrDay,xShowFlg)
    End If
 End Sub %>

<% 
Sub asHTML2() 
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			オーダーブックのメンテナンスを行うことができません。
		<br></strong></font>
	</td>
</tr>
</table>


<%
End Sub
%>

<% 
Sub asHTML1(xGyotaiTenpo,xHacchu,xKigyo,apstrYear,apstrMonth,apstrDay,xShowFlg) %>
<!--############### hidden 企業セレクトボックス（業態・店舗連動用） ##############################-->
<div style="display:none">
    <select id="idKigyoSelector"></select>
    <input type="hidden" id="idKigyoSelector_InitValue"     value="<% = xKigyo %>">
    <input type="hidden" id="idKigyoSelector_FlagNoSelect"  value="0">
    <input type="hidden" id="idKigyoSelector_ValueType"     value="0">
</div>
<!--##############################################################################################-->


<!--############### ステップ画像 #################-->
<div style="padding-left:10px; padding-bottom:20px;">   
    <table>
    <tr>
        <td>
            <img class="img_nodisp" name="imgStep1_off" alt="ステップ1：複写先検索"  src="<% = G_CON_IMG_ICON_COPY_STEP1_OFF %>">
            <img class="img_nodisp" name="imgStep1_on" alt="ステップ1：複写先検索"  src="<% = G_CON_IMG_ICON_COPY_STEP1_ON %>">
        </td>
        <td>
            <img class="img_nodisp" name="imgStep2_off" alt="ステップ2：複写先選択"  src="<% = G_CON_IMG_ICON_COPY_STEP2_OFF %>">
            <img class="img_nodisp" name="imgStep2_on" alt="ステップ2：複写先選択"  src="<% = G_CON_IMG_ICON_COPY_STEP2_ON %>">
        </td>
        <td>
            <img class="img_nodisp" name="imgStep3_off" alt="ステップ3：複写登録"  src="<% = G_CON_IMG_ICON_COPY_STEP3_OFF %>">
            <img class="img_nodisp" name="imgStep3_on" alt="ステップ3：複写登録"  src="<% = G_CON_IMG_ICON_COPY_STEP3_ON %>">
        </td>
        <td style="width:100px;">
        </td>
        <td >
            <img class="img_button img_nodisp" name="img_StepPrev" alt="前のステップへ戻る"  src="<% = G_CON_IMG_BTN_STEP_PREV %>">
        </td>
    </tr>
</table>
</div>


<div id="divCopy" class="divKensakuFrame" style="height:auto; width:800px">
<form name="frmJCopyFrom" id="idFrmCopy" action="default.asp" method="POST" target="_self" onsubmit="return false">
	
	<!--################## サブタイトル #####################-->
	<table>
	    <tr>
	        <td class="common_search_cell_header" style="text-align: center; width:200px">
	            複写元・複写先検索
	        </td>
	    </tr>
    </table>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px">
	<colgroup>
		<col width="18%">
		<col width="*">
	</colgroup>
	
	<!--################## 複写元 #####################-->
	<tr>    
	    <td class="common_search_cell_header" colspan="2" style="text-align: center">
	        複写元
	    </td>
	</tr>
	
	<!-- 発注分類単位・業態/店舗名・発注分類名 -->
	<%'■ログインユーザが「店舗」以外の場合 %>
    <% If Not apstrComType = CON_TENPO Then %>
        <tr>
	        <td class="common_search_cell_header" >
	            発注分類設定単位
	        </td>
	        <td class="cell_field">
		        <input type="radio" name="rdoUnitFrom" id="rdoUnitFrom_<%=P_CON_UNIT_FROM_GYOTAI %>" value="<%=P_CON_UNIT_FROM_GYOTAI %>" checked onclick="asChangeBunrui();">
		            <label for="rdoUnitFrom_<%=P_CON_UNIT_FROM_GYOTAI %>">業態</label>
		        <input type="radio" name="rdoUnitFrom" id="rdoUnitFrom_<%=P_CON_UNIT_FROM_TENPO %>" value="<%=P_CON_UNIT_FROM_TENPO %>" onclick="asChangeBunrui();">
		            <label for="rdoUnitFrom_<%=P_CON_UNIT_FROM_TENPO %>">店舗</label>
	        </td>
        </tr>

        <%'設定単位＝"業態" %>
        <tr id="id_cell_Gyotai">
            <td class="common_search_cell_header GyotaiSearchAreaOpener" nowrap>
                業態名
                <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idGyotaiSelector" name="selGyotai" style="width:250px" onchange="asChangeSelect(<%= P_CON_UNIT_GYOTAI %>);">
                </select>
                <input type="hidden" id="idGyotaiSelector_InitValue"          value="<% = xGyotaiTenpo %>">
                <input type="hidden" id="idGyotaiSelector_FlagNoSelect"       value="0">
                <%'<input type="hidden" id="idGyotaiSelector__FlagHacchuBunrui"  value="0">%>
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
        </tr>
     
        
        <%'設定単位＝"店舗" %>
        <tr id="id_cell_Tenpo" style="display:none;">
            <% If apstrComType = CON_SIIRE Then %>
	            <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
	        <% Else %>
	            <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
            <% End If %>
	            店舗名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idTenpoSelector" name="selTenpo" style="width:250px" onchange="asChangeSelect(<%= P_CON_UNIT_TENPO %>);">
	            </select>
	            <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = xGyotaiTenpo %>">
	            <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
	            <%'<input type="hidden" id="idTenpoSelector_FlagTenpoTanka"  value="0">%>
		        <%'<input type="hidden" id="idTenpoSelector_FlagHacchuBunrui"  value="0">%>
	            <input type="hidden" id="idTenpoSelector_FlagKeepSelected" value="1">
	            <%'■ログインユーザが「仕入先」以外の場合 %>
                <% If Not apstrComType = CON_SIIRE Then %>
                    <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                <%'■ログインユーザが「仕入先」の場合%>
                <% Else %>
                    <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
                    <input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector" >
                <%End If %>
            </td>
        </tr>
    
    <%'■ログインユーザが「店舗」の場合 %>
    <% Else %>
        <tr>
	        <td class="common_search_cell_header" >
	            店舗名
	        </td>
	        <td class="cell_field">
		        <label><%= Session("wk_BrcName") %></label>
	        </td>
        </tr>
    <% End If %>
	

	<%'発注分類(業態) %>
	<tr id="idHacchuBunrui_Gyotai">
		<td class="common_search_cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiGyotaiSelector" name="selHacchuBunruiGyotai" style="width:250px" onchange="asChangeHacchuBunrui(<%= P_CON_UNIT_GYOTAI %>);">
			</select>
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_InitValue"     value="<% = xHacchu %>">
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_IdGyotaiSelect"value="idGyotaiSelector">
			<%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idHacchuBunruiGyotaiSelector_ValueType" value="<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idHacchuBunruiGyotaiSelector_ValueType" value="<% = G_CON_S_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>
            <input type="hidden" id="idHacchuBunruiGyotaiSelector_IdKigyoSelect" value="idKigyoSelector" >
		</td>
	</tr>
	<%'発注分類(店舗) %>
	<tr id="idHacchuBunrui_Tenpo" style="display:none;">
		<td class="common_search_cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiTenpoSelector" name="selHacchuBunruiTenpo" style="width:250px" onchange="asChangeHacchuBunrui(<%= P_CON_UNIT_TENPO %>);">
			</select>
			<input type="hidden" id="idHacchuBunruiTenpoSelector_InitValue"     value="<% = xHacchu %>">
			<input type="hidden" id="idHacchuBunruiTenpoSelector_FlagNoSelect"  value="0">			
			<input type="hidden" id="idHacchuBunruiTenpoSelector_IdTenpoSelect" value="idTenpoSelector">
			<%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idHacchuBunruiTenpoSelector_ValueType" value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idHacchuBunruiTenpoSelector_ValueType" value="<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>
            <input type="hidden" id="idHacchuBunruiTenpoSelector_IdKigyoSelect" value="idKigyoSelector" >
		</td>
	</tr>
	</table>
	
	<!--################## 複写先 #####################-->
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px">
	<colgroup>
		<col width="18%">
		<col width="*">
	</colgroup>
	
	    <tr>    <!-- 複写先 -->
	        <td class="common_search_cell_header" colspan="2" style="text-align: center">
	            複写先
	        </td>
	    </tr>
    	
	    <tr>    <!-- 発注分類設定単位 -->
	        <td class="common_search_cell_header" >
	            発注分類設定単位
	        </td>
	        <td class="cell_field">
		        <input type="radio" name="rdoUnitTo" id="rdoUnitTo_<%=P_CON_UNIT_TO_GYOTAI %>" value="<%=P_CON_UNIT_TO_GYOTAI %>" checked>
		            <label for="rdoUnitTo_<%=P_CON_UNIT_TO_GYOTAI %>">業態</label>
		        <input type="radio" name="rdoUnitTo" id="rdoUnitTo_<%=P_CON_UNIT_TO_TENPO %>" value="<%=P_CON_UNIT_TO_TENPO %>">
		            <label for="rdoUnitTo_<%=P_CON_UNIT_TO_TENPO %>">店舗</label>
	        </td>
        </tr>
        
        <tr>
	    <td class="common_search_cell_header">
			<label>発注分類コード</label>
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <textarea name="HacchuCode" id="idHacchuCode_Multi" rows="3" style="text-align:right; display:none; width:70px; ime-mode:disabled;"></textarea>
		    <input type="text" id="idHacchuCode_From" name="HacchuCode_From" style="text-align:right; ime-mode:disabled; width:60px;" Maxlength=4>
		    <label>&nbsp～&nbsp</label>
		    <input type="text" id="idHacchuCode_To" name="HacchuCode_To" style="text-align:right; ime-mode:disabled; width:60px;" Maxlength=4>
		    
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
		<td class="cell_field" style="padding: 3px;">
		    <label>&nbsp＊&nbsp</label>
		    <input type="text" id="idHacchuName" name="HacchuName" style="width:250px" Maxlength=20>
		    <label>&nbsp＊&nbsp</label>
		</td>
	</tr>
	
	<tr>    <!-- 基準日 -->
	    <td class="common_search_cell_header" rowspan="2">
			基準日
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <div class="left">
		        <!-- 年 -->
	            <%'管理者 %>
	            <% If apstrComType_sub = CON_ASPIT Then %>
	                <input type="text" id="idRecordYear" name="selRecordYear_K" class="txtNum4" value='<%=apstrYear%>' maxlength="4" style="text-align:right; width:38px; vertical-align:middle;" onchange="afGetYoubi_R(); asSet_ShiyouKikan();"> 年       
		        <% Else %>    
        		
		        <%'管理者以外 %>    
                <select id="idRecordYear" name="selRecordYear" class="selNum4" onchange="asSet_ShiyouKikan();">
                    <% Call csMakeNumberListStep(apstrYear - 2, apstrYear + 2, 1, 4, Cstr(apstrYear), Null, false) %>
                </select> 年
		        <% End If %>
        		
		        <!--月-->
		        <select id="idRecordMonth" name="selRecordMonth" class="selNum2" onchange="asSet_ShiyouKikan();">
		            <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apstrMonth, 2), Null, false) %>
		        </select> 月
        		
		        <!--日-->
		        <select id="idRecordDay" name="idRecordDay" class="selNum2" onchange="asSet_ShiyouKikan();">
		            <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apstrDay, 2), Null, false) %>
		        </select> 日
                
                <!--曜日-->
		        <font id="idRecordYoubi"></font>&nbsp;
        		
		        <!-- カレンダー -->
	            <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				        onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', asSet_ShiyouKikan, '<%= apstrYear - 2%>', '<%= apstrYear + 1%>', 200, 100);">															
		    </div>
		</td>
	</tr>
	<tr>
	    <td class="cell_field" style="padding: 3px;" colspan="3">
	        <input type="checkbox" name="chkUse_<%=P_CON_DATE_FIN %>"    id="chkUse_<%=P_CON_DATE_FIN %>"   ><label for="chkUse_<%=P_CON_DATE_FIN %>" id="labUse_<%=P_CON_DATE_FIN %>"></label>
	        <input type="checkbox" name="chkUse_<%=P_CON_DATE_NOW %>"    id="chkUse_<%=P_CON_DATE_NOW %>"   ><label for="chkUse_<%=P_CON_DATE_NOW %>" id="labUse_<%=P_CON_DATE_NOW %>"></label>
	        <input type="checkbox" name="chkUse_<%=P_CON_DATE_BEFORE %>" id="chkUse_<%=P_CON_DATE_BEFORE %>"><label for="chkUse_<%=P_CON_DATE_BEFORE %>" id="labUse_<%=P_CON_DATE_BEFORE %>"></label>
	    </td>
	</tr>
	<% IF xShowFlg = "True" Then %>
	<tr>
	    <td class="common_search_cell_header">
			<label>使用業務区分</label>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_OR %>"     id="chkGyomu_<%=P_CON_GYOMU_OR %>">     <label for="chkGyomu_<%=P_CON_GYOMU_OR %>">在庫・発注で使用</label>
		    <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_HACCHU %>" id="chkGyomu_<%=P_CON_GYOMU_HACCHU %>"> <label for="chkGyomu_<%=P_CON_GYOMU_HACCHU %>">発注でのみ使用</label>
	        <input type="checkbox" name="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>"  id="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>">  <label for="chkGyomu_<%=P_CON_GYOMU_ZAIKO %>">在庫でのみ使用</label>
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
	<input type="hidden" id="idSelect_Common_FormId"            value="divCopy" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

	<input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= G_CON_MASTER_REFER_TYPE_MASTER %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="True">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonKigyoCd %>">
	
	<%'個別画面用hidden項目 %>
	<input type="hidden" name="hidHacchuCodeTmp"  id="hidHacchuCodeTmp">
	<input type="hidden" id="idhidHacchuBunruiGyotai"	value="">
	<input type="hidden" id="idhidHacchuBunruiTenpo"	value="">
	<input type="hidden" id="idhidShowFlg"	            value="<%=xShowFlg %>">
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
<!--【prototype】▼明細表示部DIV▼--><br>
<div id="divCopyResult" style="height:auto;">
</div>

<% End Sub %>