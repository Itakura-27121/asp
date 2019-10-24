<!-- meisai_html_smartphone.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asMakeMeisaiHTML_SmartPhone()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML_SmartPhone()
'*  機能概要    : ｽﾏｰﾄﾌｫﾝ表示画面の制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************

	Dim xIdx
	Dim apintYear
	Dim apintMonth
	Dim apintDate
	
	apintYear = CLng(left(apstrSysDate,4))
	apintMonth = CLng(mid(apstrSysDate,6,2))
	apintDate = CLng(right(apstrSysDate,2))	
%>

<div class="global-main">

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message_SmartPhone

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" name="divMeisai">
<form name="frmMeisai" id="idFrmMeisai">
<table width="100%" align="center">
<tr><td  class="cell_right">
	<!-- 登録ボタン -->
	<img src="<% = P_CON_IMG_BTN_COMMON_ORDER_TOUROKU %>" name="imgCommonOrderTouroku" alt="通常発注方法として登録" class="img_right img_button" style="display:none;"/>
	<img src="<% = P_CON_IMG_BTN_COMMON_ORDER_TOUROKU %>" name="imgDummyCommonOrderTouroku" alt="通常発注方法として登録" class="img_right"/>
</td></tr>
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
		<%If apstrwkComType = CON_TENPO Then %>
		<td class="cell_header">
				店舗名
			</td>
			<td class="cell_field">
				<label id = "idTenpoSelector" value="<%=aplngLogonTempoCd%>"><%=Trim(Session("wk_BrcName"))%></label>
			</td>
		<%Else%>
		<td class="cell_header_search TenpoSearchAreaOpener" style="padding: 3px;" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="0" />
			<input type="hidden" class="LayerLeft" value="0" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue" value="<% = 1 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
		<%End If%>
	</tr>
	<tr>
		<td class="cell_header">
			部門名
		</td>
		<td class="cell_field">
			<select id="idBumonSelector" name="selBumon" class="sel_100per">
			</select>
			<input type="hidden" id="idBumonSelector_InitValue" value="<% = 0 %>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
			
			<%If CLng(aparrOrderBaseList(P_CON_HUKUSUBUMON_HATYU,0)) = 1 Then%>
				<input type="hidden" id="idBumonSelector_FlagAllBumon" value="0">
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			発注分類
		</td>
		<td class="cell_field">
			<select id="idOrderBunruiSelector" name="selOrderBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idOrderBunruiSelector_IdBumonSelect"      value="idBumonSelector">
		    <%If apstrwkComType = CON_TENPO Then %>
			    <input type="hidden" id="idOrderBunruiSelector_TenpoCD"            value="<%=aplngLogonTempoCd%>">
            <%Else%>
			    <input type="hidden" id="idOrderBunruiSelector_TenpoCD"            value="">
            <%End If%>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			科目指定
		</td>
		<td class="cell_field">
			<select id="idKamokuSelector" name="selKamoku" class="sel_100per" <%If aparrOrderBaseList(P_CON_KAMOKU_SHITEI,0) ="0" Then%>disabled="disabled"<%End If%>>
			</select>
			<input type="hidden" id="idKamokuSelector_InitValue" value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idKamokuSelector_NoSelectLabelType"  value="<%=G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI %>">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"     value="<% = G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM %>">
			<input type="hidden" id="idKamokuSelector_CostKubun"     value="<% = G_CON_KAMOKU_SELECT_COST_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun" value="<% = G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			発注想定日
		</td>
		<td class="cell_field">
			<!-- 年 -->
			<select size="1" id="idFromYear" name="selFromYear" width="20px" onchange="afGetYoubi();">
			<%
			for xIdx = apintYear to  apintYear + 1
				if xIdx = apintYear then%>
					<option value="<%= xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next%>
			</select>	年
			<!--月-->
			<select size="1" id="idFromMonth" name="selFromMonth" width="20px"  onchange="afGetYoubi();">
				<%
				for xIdx = 1 to 12
					if xIdx = apintMonth then%>
						<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
					<%end if
				next%>
			</select>	月
			<!--日-->
			<select size="1" id="idFromDay" name="selFromDay" width="20px" onchange="afGetYoubi();">
				<%
				for xIdx = 1 to 31
					if xIdx = apintDate then%>
						<option value="<%= right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
					<%end if
				next%>
			</select>	日
			
			<!--曜日-->
			<font id="idFromYoubi"></font>&nbsp;
			
			<!-- カレンダー -->
			<img id="idCalenderFrom" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '発注想定日', '', afGetYoubi, '<%= apintYear%>', '<%= apintYear + 1%>', 0, 0);">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示順
		</td>
		<td class="cell_field">
			<select id="idViewNumberSelector" name="selViewNumber" class="sel_100per">
				<% For xIdx = 0 To aparrHyojiJunListCnt - 1 %>
				<option value="<% = aparrHyojiJunList(0,xIdx) %>" >
					<% = aparrHyojiJunList(1,xIdx) %></option>
				<%Next%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			切替曜日
		</td>
		<td class="cell_field">
			<select id="idChangeWeek" name="SelChangeWeek" class="sel_100per" 
				<%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>>
			<% For xIdx = 0 To 6 %>
				<option value="<% = xIdx + 1 %>" <% = cfCompareToSelected(aparrOrderBaseList( P_CON_HATYU_KIRIKAE,0), xIdx + 1) %>>
					<% = aparrYoubi(xIdx) %></option>
			<% Next %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			基点曜日
		</td>
		<td class="cell_field">
			<select id="idKitenWeek" name="selKitenWeek" class="sel_100per" 
				<%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>>
			<% For xIdx = 0 To 6 %>
				<option value="<% = xIdx + 1 %>" <% = cfCompareToSelected(aparrOrderBaseList( P_CON_HATYU_KITEN,0), xIdx + 1) %>>
					<% = aparrYoubi(xIdx) %></option>
			<% Next %>
			<% For xIdx = 7 To 10 %>
				<option value="<% = xIdx + 3 %>" <% = cfCompareToSelected(aparrOrderBaseList( P_CON_HATYU_KITEN,0), xIdx + 3) %>>
					<% = aparrYoubi(xIdx) %></option>
			<% Next %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header" >
			明細<br>自動表示
		</td>
		<td class="cell_field">
			<table><tr><td align="center" valign="top">
			<input type="checkbox" id="chkMeisaiJidoHyoji" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>/>
			</td><td>
			<label for="chkMeisaiJidoHyoji"  style="font-size: 12px;">発注(週間発注)入力画面で、明細(入力情報)データを自動表示する</label><br>
			<span style="color:gray;font-size: 12px;">※発注分類が指定されていることが前提となります。<br>
			発注分類が「選択なし」の場合、自動表示は行いません。</span>
			</td></tr></table>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			前週<br>同曜日実績
		</td>
		<td class="cell_field">
			<table><tr><td align="center" valign="top">
			<input type="checkbox" id="chkZensyuJiseki" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>/>
			</td><td>
			<label for="chkZensyuJiseki"  style="vertical-align: middle;font-size: 12px;">前週発注実績を前週同曜日発注実績を発注数量入力欄に自動表示する</label><br>
			<span style="color:gray;font-size: 12px;">※既に発注入力済み(締済み含む)の欄には、前週同曜日発注実績は表示しません。</span>
			</td></tr></table>
		</td>
	</tr>
	</table>
</td>
</tr>
</table>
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

	<input type="hidden" id="idSysDate" value="<%=apstrSysDate%>" />
	<input type="hidden" id="idOederBaseList"   value="<%=apstrOederBaseList%>" />
		
	<%'表示検索項目%>
	<input type="hidden" id="chkKensaku_HatyuBunrui" 		value="1"/>
	<input type="hidden" id="chkKensaku_Shiiresaki" 		value="1"/>
	<input type="hidden" id="chkKensaku_HaisouPattern" 		value="1" />
	<input type="hidden" id="chkKensaku_SyokuzaiDaiBunrui" 	value="1"/>
	<input type="hidden" id="chkKensaku_SyokuzaiTyuBunrui" 	value="1"/>
	<input type="hidden" id="chkKensaku_SyokuzaiCd" 		value="1"/>
	<input type="hidden" id="chkKensaku_SyokuzaiName" 		value="1"/>

</form>

<form  method="post" name="formsubmit" id="formsubmit">
	    <!-- 更新用引き継ぎ項目 -->
	    <input type="hidden" name="hidSenimoto"  						id="hidSenimoto"   						value="THF010">	<!-- 遷移元 -->
	    <input type="hidden" name="hidTenpoCD"  						id="hidTenpoCD"   						value="0">	<!-- 店舗コード -->
	    <input type="hidden" name="hidTenpoMeisho"  				 	id="hidTenpoMeisho"   					value="0">	<!-- 店舗名称 -->
	    <input type="hidden" name="hidBumonCD"  		 				id="hidBumonCD"   						value="0">	<!-- 部門コード -->
	    <input type="hidden" name="hidZenBumonFlag"  		 			id="hidZenBumonFlag"   					value="0">	<!-- 全部門ﾌﾗｸﾞ -->
	    <input type="hidden" name="hidBumonMeisho"  		 			id="hidBumonMeisho"   					value="0">	<!-- 部門名称 -->
	    <input type="hidden" name="hidHatchuBunruiShubetsu"  			id="hidHatchuBunruiShubetsu"   			value="0">	<!-- 発注分類種別 -->
	    <input type="hidden" name="hidHatchuBunruiCD"  	 				id="hidHatchuBunruiCD"   				value="0">	<!-- 発注分類コード -->
	    <input type="hidden" name="hidZenshuJissekiHyojiKubun"  		id="hidZenshuJissekiHyojiKubun"   		value="0">	<!-- 前週実績表示区分 -->
	    <input type="hidden" name="hidJidoHyojiKubun"  		 			id="hidJidoHyojiKubun"   				value="0">	<!-- 自動表示区分 -->
	    <input type="hidden" name="hidHyojiJun"  		 				id="hidHyojiJun"   						value="0">	<!-- 表示順 -->
	    <input type="hidden" name="hidHatchuSoteibi"  					id="hidHatchuSoteibi"   				value="0">	<!-- 発注想定日 -->
	    <input type="hidden" name="hidShiteiKamokuCD"  	 				id="hidShiteiKamokuCD"   				value="0">	<!-- 指定科目コード -->
	    <input type="hidden" name="hidShiteiKamokuMeisho"  		 		id="hidShiteiKamokuMeisho"   			value="0">	<!-- 指定科目名称 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_HatchuBunrui"  	id="hidKensakuHyojiKubun_HatchuBunrui"  value="0">	<!-- 検索部発注分類表示区分 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_Shiiresaki"  	id="hidKensakuHyojiKubun_Shiiresaki"   	value="0">	<!-- 検索部仕入先表示区分 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_HaisoPattern"  	id="hidKensakuHyojiKubun_HaisoPattern"  value="0">	<!-- 検索部配送パターン表示区分 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_Daibunrui"  	id="hidKensakuHyojiKubun_Daibunrui"   	value="0">	<!-- 検索部食材大分類表示区分 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_Chubunrui"  	id="hidKensakuHyojiKubun_Chubunrui"   	value="0">	<!-- 検索部食材中分類表示区分 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_ShokuzaiCD"  	id="hidKensakuHyojiKubun_ShokuzaiCD"   	value="0">	<!-- 検索部食材コード表示区分 -->
	    <input type="hidden" name="hidKensakuHyojiKubun_ShokuzaiMeisho"	id="hidKensakuHyojiKubun_ShokuzaiMeisho" value="0">	<!-- 検索部食材名称表示区分 -->
	    <input type="hidden" name="hidKirikaeYobi"						id="hidKirikaeYobi" 					value="0">	<!-- 切替曜日 -->
	    <input type="hidden" name="hidKitenYobi"						id="hidKitenYobi"						 value="0">	<!-- 基点曜日 -->
	    
</form>
<br>
        <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0" id="TabSmaCommand">
		<%If (aparrItiranCmd) Then%>
        <tr>
            <td width=100% class="cell_movelist img_button" name="imgCmdOrderView">
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">発注状況一覧</td>
                    <td width="20px"><img src="../thf010/images/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
		</tr>
		<%End If%>
		<%If (aparrInputCmd) Then%>
		<tr>
            <td width=100% class="cell_movelist img_button" name="imgCmdOrderInput">
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">発注入力</td>
                    <td width="20px"><img src="../thf010/images/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
		</tr>
		<%End If%>
		<%If(aparrWeekInputCmd) Then%>
		<tr>
            <td width=100% class="cell_movelist img_button" name="imgCmdWeekOrderInput">
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">週間発注入力</td>
                    <td width="20px"><img src="../thf010/images/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
		</tr>
		<%End If%>
        </table>
        
        <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0" id="DummyTabSmaCommand">
		<%If (aparrItiranCmd) Then%>
        <tr>
            <td width=100% class="cell_movelist">
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">発注状況一覧</td>
                    <td width="20px"><img src="../thf010/images/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
		</tr>
		<%End If%>
		<%If (aparrInputCmd) Then%>
		<tr>
            <td width=100% class="cell_movelist">
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">発注入力</td>
                    <td width="20px"><img src="../thf010/images/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
		</tr>
		<%End If%>
		<%If(aparrWeekInputCmd) Then%>
		<tr>
            <td width=100% class="cell_movelist">
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">週間発注入力</td>
                    <td width="20px"><img src="../thf010/images/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
		</tr>
		<%End If%>
        </table>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_NoFrame_Param(False)
%>
</div>

<div id ="divSyousai">
</div>
<%
End Sub
%>


<%
Sub asCreateHtml_Common_Message_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message_SmartPhone() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:100%; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml_SmartPhone(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml_SmartPhone
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:100%; text-align:center;"><%= vMessage %></div>
</div>

<%
End Sub
%>










