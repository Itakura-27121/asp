<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<br>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:840px;">
	<form method="POST" name="frmSearch" onsubmit="return false" target="_self">
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">

    <tr>
		<td width="100px" class="cell_header" nowrap>
			出力パターン
		</td>
		<td colspan="3" class="cell_field" nowrap>
			<input type="radio" name="rdoOutput" id="rdoOutput_0" class="OutputPattern" value="0" <% = cfCompareToChecked(apintDefaultOutput, 0) %> >
			<label for="rdoOutput_0">店舗別</label>
			<input type="radio" name="rdoOutput" id="rdoOutput_1" class="OutputPattern" value="1" <% = cfCompareToChecked(apintDefaultOutput, 1) %>>
			<label for="rdoOutput_1">食材別</label>
			<INPUT type="hidden" name="hidOutput" value="0">
		</td>
	</tr>
    
     <tr>
		<td width="100px" class="cell_header" nowrap>
			単位指定
		</td>
		<td colspan="3" class="cell_field" nowrap>
			<input type="radio" name="rdoTanni" id="rdoTanni_0" value="0" <% = cfCompareToChecked(apintDefaultTanni, 0) %> >
			<label for="rdoTanni_0">単価単位</label>
			<input type="radio" name="rdoTanni" id="rdoTanni_1" value="1" <% = cfCompareToChecked(apintDefaultTanni, 1) %>>
			<label for="rdoTanni_1">発注単位</label>
			<INPUT type="hidden" name="hidTanni" value="0">
		</td>
	</tr>
    	
	<tr>
		<td width="100px" class="cell_header" nowrap>
			日付指定
		</td>
		<td colspan="3" class="cell_field" nowrap>
			<input type="radio" name="rdoDay" id="rdoDay_0" value="0" <% = cfCompareToChecked(apintDefaultDay, 0) %> >
			<label for="rdoDay_0">受注日</label>
			<input type="radio" name="rdoDay" id="rdoDay_1" value="1" <% = cfCompareToChecked(apintDefaultDay, 1) %>>
			<label for="rdoDay_1">納品日</label>
			<input type="radio" name="rdoDay" id="rdoDay_2" value="2" <% = cfCompareToChecked(apintDefaultDay, 2) %> >
			<label for="rdoDay_2">ﾋﾟｯｷﾝｸﾞ日</label>
			<INPUT type="hidden" name="hidDay" value="0">
		</td>
	</tr>
	<tr>
			<%
				call asSet_Shitei  '指定日表示HTML
			%>
		</tr>
		<tr>
			<% call asSet_Koushinbi '更新日表示HTML %>
		</tr>
	<tr>
		<td width="100px" class="cell_header" nowrap>
			改ページ条件
		</td>
		<td colspan="3" class="cell_field" nowrap>
		    <input type="checkbox" name="chkPage_Picking" id="chkPage_Picking" value="1">
			<label for ="chkPage_Picking">ピッキング日</label>
			<input type="checkbox" name="chkPage_Nouhin" id="chkPage_Nouhin" value="1">
			<label for ="chkPage_Nouhin">納品日</label>
			<input type="checkbox" name="chkPage_Haisou" id="chkPage_Haisou"  value="1">
			<label for ="chkPage_Haisou">配送パターン</label>
			<input type="checkbox" name="chkPage_Kamoku" id="chkPage_Kamoku" value="1">
			<label for ="chkPage_Kamoku">科目</label>
			<input type="checkbox" name="chkPage_Kanri" id="chkPage_Kanri" value="1">
			<label for ="chkPage_Kanri">管理番号</label>
			<INPUT type="hidden" name="hidKaiPage" id="hidKaiPage" value="0">
		</td>
	</tr>
	<tr>
		<td width="100px" class="cell_header" nowrap>
			表示順
		</td>
		<td colspan="3" class="cell_field" nowrap>
			<input type="radio" name="rdoSort" id="rdoSort_0" value="0" <% = cfCompareToChecked(apintDefaultSort, 0) %>>
			<label for ="rdoSort_0">棚番コード</label>
			<input type="radio" name="rdoSort" id="rdoSort_1" value="1" <% = cfCompareToChecked(apintDefaultSort, 1) %>>
			<label for ="rdoSort_1">棚番名</label>
			<input type="radio" name="rdoSort" id="rdoSort_2" value="2" <% = cfCompareToChecked(apintDefaultSort, 2) %>>
			<label for ="rdoSort_2">食材コード</label>
			<INPUT type="hidden" name="hidSort" value="0">
		</td>
	</tr>
	<% if apstrWkComType = CON_HONBU then		'本部の場合のみ配送部門セレクトを表示 %>
	    <tr>
		    <td width="100px" class="cell_header" nowrap>
			    配送部門
		    </td>
		    <td colspan="3" class="cell_field" style="padding: 3px; width: 300px;" nowrap>
			    <select size="1" id="idHaisoubumonSelector" name="selHaisoList" class="sel_100per">
				</select>
				<input type="hidden" id="idHaisoubumonSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idHaisoubumonSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idHaisoubumonSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idHaisoubumonSelector_ThisTenpoKubun" value="<% = G_CON_TENPO_KBN_HAISOU %>">
		    </td>
	    </tr>
	<% End If %>   
	<tr>
	    <td width="100px" class="cell_header" nowrap>
		    科目名
	    </td>
	    <td colspan="3" class="cell_field" style="padding: 3px; width: 300px;" nowrap>
		    <select id="idKamokuSelector" name="selKamoku" class="sel_100per">
		    </select>
		    <input type="hidden" id="idKamokuSelector_InitValue"     value="<% = 0 %>">
		    <input type="hidden" id="idKamokuSelector_FlagNoSelect"  value="1">
		    <input type="hidden" id="idKamokuSelector_ValueType"     value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
		    <input type="hidden" id="idKamokuSelector_SummaryKubun"  value="<% = G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM %>">
		    <input type="hidden" id="idKamokuSelector_CostKubun"     value="<% = G_CON_KAMOKU_SELECT_COST_KUBUN_ALL %>">
		    <input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"  value="<% = G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU %>">
	    </td>
	</tr>
	<tr>
		<td width="100px" class="cell_header" nowrap>
			地区名
		</td>
		<td width="300px" class="cell_field cell_center" style="padding: 3px;" nowrap>
			<select id="idChikuSelector" name="selChiku" style="width:290px;" size="5" multiple>
			</select>
			<input type="hidden" id="idChikuSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td width="100px" class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td width="300px" class="cell_field cell_center" style="padding: 3px;" nowrap>
			<select id="idTenpoSelector" name="selTenpo" style="width:290px;" size="5" multiple>
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
	</tr>
	<tr>
		<td width="100px" class="cell_header" nowrap>
		    配送パターン
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3" nowrap>
			<select id="idHaisoPatternSelector" name="selHaisoPattern" style ="width: 300px;" >
			<%
			    call csMakeList(aparrMeisai_HaisoPattern,0,1,"NOSELECT",True,apintMeisai_HaisoPatternCnt)
			 %>
			</select>
		    &nbsp;
	        <input type="checkbox" name="chkHaisouSyuuyaku" id="idchkHaisouSyuuyaku" value="1" >
	        <label for="idchkHaisouSyuuyaku">配送パターン単位で集約する</label>
	    </td>
	</tr>
	<tr>
		<td width="100px" class="cell_header" nowrap>
			管理番号
		</td>
		<td colspan="3" class="cell_field" style="padding: 3px;" nowrap>
			<input type="text" name="txtKanriNo" id="idtxtKanriNo" class="txtNum10" style="text-align: right; width: 100px;height:95%;" maxlength="10">
		</td>
	</tr>
	</table>
	<br>
	<%'リセットボタン%>
	<img name="imgReset" src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_right img_button" >
	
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
	</form>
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
<br>
<div id="divMeisai" style="height:auto;">
</div>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)

End Sub


Sub asSet_Shitei()
'************************************************************************
'*  関数名　　  : Sub asSet_Shitei() 
'*  機能概要　  : 検索条件の指定日データセット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : デフォルト値：システム日付
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
	Dim xYear_First		'年始め
	Dim xYear_Last		'年終わり


	'年始め、終わりセット
	xYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))	'システム年 - 2年
	xYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))		'システム年 + 2年
%>	
	<td width="100px" class="cell_header" nowrap>
	 	指定日
	</td>
	<td colspan="3" class="cell_field" nowrap>
	    <!--年セット-->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="Shitei_Year" name="Shitei_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=Cint(Year(now))%>"  onChange="afGetYoubi_Shitei();">&nbsp;年
	    <% Else %>
	 	<select size="1" id="Shitei_Year" name="Shitei_Year" class="selNum4" onChange="afGetYoubi_Shitei();">
	 	    <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFill(cstr(Year(now)),4), null, false) %>
	 	</select>
	 	年
		<%End If %>
			
	    <!--月セット-->
	 	<select size="1" id="Shitei_Month" name="Shitei_Month" class="selNum2" onChange="afGetYoubi_Shitei();">
	 	<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFill(cstr(Month(now)),2), null, false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="Shitei_Day" name="Shitei_Day" class="selNum2" onChange="afGetYoubi_Shitei();">
	 	<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFill(cstr(Day(now)),2), null, false) %>
	 	</select>
	 	日
	 	<font id="Shitei_Youbi"></font>&nbsp;
		<img id="idCalender_Shiteibi" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('Shitei_Year', 'Shitei_Month', 'Shitei_Day', '指定日', null,afGetYoubi_Shitei, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
	 </td>
	 

	<%
end sub
%>

<%
Sub asSet_Koushinbi()
'************************************************************************
'*  関数名　　  : Sub asSet_Koushinbi() 
'*  機能概要　  : 検索条件の更新日データセット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
	Dim xYear_First		'年始め
	Dim xYear_Last		'年終わり
	Dim xIdx			'ループカウンタ

	'年始め、終わりセット
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))	'システム年 - 1年
	xYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))		'システム年 + 1年
%>	
	<td width="100px" class="cell_header" nowrap>
		更新日
	</td>
	<td colspan="3" class="cell_field" nowrap>
	    <!-- 年セット -->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text" id="Koushinbi_Year" name="Koushinbi_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  onChange="afGetYoubi_Koushin();">&nbsp;年
	    <% Else %>
		    <select size="1" id="Koushinbi_Year" name="Koushinbi_Year" class="selNum4" onChange="afGetYoubi_Koushin();">
		        <%Call csMakeNumberList(xYear_First,xYear_Last,4,9999,9999) %>
		    </select>
		    年
		<%End If%>
			
		<!-- 月セット -->
		<select size="1" id="Koushinbi_Month" name="Koushinbi_Month" class="selNum2" onChange="afGetYoubi_Koushin();">
		    <%Call csMakeNumberList(1,12,2,99,99) %>
		</select>
		月
			
		<!-- 日セット -->
		<select size="1" id="Koushinbi_Day" name="Koushinbi_Day" class="selNum2" onChange="afGetYoubi_Koushin();">
		    <%Call csMakeNumberList(1,31,2,99,99) %>
		</select>
		日
		<font id="Koushin_Youbi"></font>&nbsp;
		<img id="idCalender_Koushinbi" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('Koushinbi_Year', 'Koushinbi_Month', 'Koushinbi_Day', '更新日', null,afGetYoubi_Koushin, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
		
		<!-- 時セット -->
		<select size="1" id="Koushin_Hour" name="Koushin_Hour"class="selNum2">
		    <%Call csMakeNumberList(0,23,2,99,99) %>
		</select>
		時
		<!-- 分セット -->
		<select size="1" id="Koushin_Min" name="Koushin_Min" class="selNum2">
		    <%Call csMakeNumberList(0,59,2,99,99) %>
		</select>
		分&nbsp;&nbsp;&nbsp;&nbsp;
		以降に更新されたデータ
		
		<!--入力チェック用hidden項目 -->
		<input type="hidden" id="hidKoushinbi_Year" name="Koushinbi_Year" value="9999">
	</td>

	<%
end sub
%>