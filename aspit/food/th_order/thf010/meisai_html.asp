<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 21.12.16 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xIdx
	
	Dim apintYear
	Dim apintMonth
	Dim apintDate
	
	apintYear = CLng(left(apstrSysDate,4))
	apintMonth = CLng(mid(apstrSysDate,6,2))
	apintDate = CLng(right(apstrSysDate,2))	
%>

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
<div id="divMeisai" style="height:auto; width:950px">
<form name="frmMeisai" id="idFrmMeisai">
<table width="100%">
<tr><td>
	<!-- 登録ボタン -->
	<img src="<% = P_CON_IMG_BTN_COMMON_ORDER_TOUROKU %>" name="imgCommonOrderTouroku" alt="通常発注方法として登録" class="img_right img_button"/>
</td></tr>
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_headline">
		基本表示設定内容
		</td>
	</tr>
	</table>
</td></tr>
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="300px">
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">
			各画面で使用される条件
		</td>
	</tr>
	<tr>
		<%If apstrwkComType = CON_TENPO Then %>
		<td class="cell_header">
				店舗名
			</td>
			<td class="cell_field">
				<label id = "idTenpoSelector" value="<%=aplngLogonTempoCd%>"><%=Trim(Session("wk_BrcName"))%></label>
			</td>
		<%Else%>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue" value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
		<%End If%>
		<td class="cell_header">
			部門名
		</td>
		<td class="cell_field">
			<select id="idBumonSelector" name="selBumon" class="sel_100per" onchange="">
			</select>
			<input type="hidden" id="idBumonSelector_InitValue" value="<% = 0 %>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
			<%If CLng(aparrOrderBaseList(P_CON_HUKUSUBUMON_HATYU,0)) = 1 Then%>
				<input type="hidden" id="idBumonSelector_FlagAllBumon" value="1">
			<%End If%>

		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuOrderBunrui')">
				発注分類
			</span>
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
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuKamokuShitei')">
				科目指定
			</span>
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
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuOrderSouteiDay')">
				発注想定日
			</span>
		</td>
		<td class="cell_field">
			<!-- 年 -->
			<select size="1" id="idFromYear" name="selFromYear" class="selNum5" onchange="afGetYoubi();">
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
			<select size="1" id="idFromMonth" name="selFromMonth" class="selNum3" onchange="afGetYoubi();">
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
			<select size="1" id="idFromDay" name="selFromDay" class="selNum3" onchange="afGetYoubi();">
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
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '発注想定日', '', afGetYoubi, '<%= apintYear%>', '<%= apintYear + 1%>', 200, 100);">
			<img id="idCalenderFrom_F" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		</td>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuDisplayNum')">
				表示順
			</span>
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
	</table>
	
	<br>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="300px">
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">
			週間発注入力画面でのみ使用される条件
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuChangeWeek')">
				切替曜日
			</span>
		</td>
		<td class="cell_field">
			<select id="idChangeWeek" name="SelChangeWeek" class="selNum6" 
				<%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>>
			<% For xIdx = 0 To 6 %>
				<option value="<% = xIdx + 1 %>" <% = cfCompareToSelected(aparrOrderBaseList( P_CON_HATYU_KIRIKAE,0), xIdx + 1) %>>
					<% = aparrYoubi(xIdx) %></option>
			<% Next %>
			</select>
		</td>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuPointWeek')">
				基点曜日
			</span>
		</td>
		<td class="cell_field">
			<select id="idKitenWeek" name="selKitenWeek" class="selNum6" 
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
	</table>
	
	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_headline">
		詳細表示設定内容
		</td>
	</tr>
	</table>
</td></tr>
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header" >
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuJidoDisplay')">
				明細自動表示
			</span>
		</td>
		<td class="cell_field">
			<input type="checkbox" id="chkMeisaiJidoHyoji" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
			<% = cfCompareToChecked(aparrOrderBaseList( P_CON_MEISAI_JIDO_HYOJI,0), 1) %>/>
			<label for="chkMeisaiJidoHyoji">発注(週間発注)入力画面で、明細(入力情報)データを自動表示する</label><br>
			<span style="color:gray;">&emsp;※発注分類が指定されていることが前提となります。<br>
			&emsp;&emsp;発注分類が「選択なし」の場合、自動表示は行いません。<br></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuSameWeekResult')">
				前週同曜日実績
			</span>
		</td>
		<td class="cell_field">
			<input type="checkbox" id="chkZensyuJiseki" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
			<% = cfCompareToChecked(aparrOrderBaseList( P_CON_ZENSYU_JISEKI,0), 1) %>/>
			<label for="chkZensyuJiseki">前週同曜日発注実績を発注数量入力欄に自動表示する</label><br>
			<span style="color:gray;">&emsp;※既に発注入力済み(締済み含む)の欄には、前週同曜日発注実績は表示しません。</span>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuKensakuItem')">
				表示検索項目
			</span>
		</td>
		<td class="cell_field">
			<table width="400px">
			<tr><td>
				<input type="checkbox" id="chkKensaku_HatyuBunrui" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList(P_CON_HATYUBUNRUI,0), 1) %>/>
				<label for="chkKensaku_HatyuBunrui">発注分類</label>
			</td><td>
				<input type="checkbox" id="chkKensaku_Shiiresaki" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList( P_CON_SHIIRESAKI,0), 1) %>/>
				<label for="chkKensaku_Shiiresaki">仕入先</label>
			</td><td colspan="2">
				<input type="checkbox" id="chkKensaku_HaisouPattern" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList( P_CON_HAISOU_PATTTERN,0), 1) %>/>
				<label for="chkKensaku_HaisouPattern">配送パターン</label><br>
			</td></tr>
			<tr><td>
				<input type="checkbox" id="chkKensaku_SyokuzaiDaiBunrui" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList( P_CON_SYOKUZAI_DAIBUNRUI,0), 1) %>/>
				<label for="chkKensaku_SyokuzaiDaiBunrui">食材大分類</label>
			</td><td>
				<input type="checkbox" id="chkKensaku_SyokuzaiTyuBunrui" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList( P_CON_SYOKUZAI_TYUBUNRUI,0), 1) %>/>
				<label for="chkKensaku_SyokuzaiTyuBunrui">食材中分類</label>
			</td><td>
				<input type="checkbox" id="chkKensaku_SyokuzaiCd" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList( P_CON_SYOKUZAI_CD,0), 1) %>/>
				<label for="chkKensaku_SyokuzaiCd">食材コード</label>
			</td><td>
				<input type="checkbox" id="chkKensaku_SyokuzaiName" value="1" <%If apstrwkComType = CON_TENPO And CLng(aparrOrderBaseList( P_CON_TENPO_SETEI_KYOKA,0)) = 0 Then%>disabled="true"<%End If%>
					<% = cfCompareToChecked(aparrOrderBaseList( P_CON_SYOKUZAI_NAME,0), 1) %>/>
				<label for="chkKensaku_SyokuzaiName">食材名称</label>
			</td></tr>
			</table>
		</td>
	</tr>
	</table>
</td>
</tr>
<tr>
<td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjClearSubWin();" />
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
</FORM>
</div>

<div id ="divSyousai">
</div>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

End Sub

%>
