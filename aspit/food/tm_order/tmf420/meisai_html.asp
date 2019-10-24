<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 15.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
	Dim xIdx
%>


<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
    <form method="POST" name="frmSearch" onsubmit="return false" target="_self">
	
	<%'タブレット表示時にリセットボタンがずれるためテーブルを二重化 %>
	<table width="100%">
	<tr><td>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150">
		<col width="*">
	</colgroup>
	<!-- 表示件数 -->
	<tr>
		 <td class="cell_header2" nowrap>
		      表示件数
		    </td>
		    <td class="cell_field tbl_border" colspan = "3">
		    <select id="sel_MaxCount" class="selNum3" >
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>&nbsp;件
		    </td>
	</tr>
	<!-- ステータス -->
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_STATUS %>" class="cell_header2" nowrap>
				ステータス
		</td>
		<td class="cell_field" colspan = "3" nowrap>
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_ALL%>" value="<%=P_CON_STATUS_ALL%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_ALL) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_ALL%>">全件</label>&nbsp;
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>" value="<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_UNAPPROVED_SHINKI_ONLY) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>">未承認（新規のみ）</label>&nbsp;
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>" value="<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>">未承認（更新のみ）</label>&nbsp;
            
            <label class="clsUpdateToriEndDateCheck" style="margin-left:21px;">
            <input type="checkbox" name="chkUpdateToriEndDateOnly" id="chkUpdateToriEndDateOnly" value="1" <% = cfCompareToChecked(apintDefaultUpdateToriEndDateOnly, 1)%>/>取扱終了日の更新のみ
            </label>
			<br>
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>" value="<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>">未承認（新規／更新）</label>&nbsp;
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_UNCHECKED%>" value="<%=P_CON_STATUS_UNCHECKED%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_UNCHECKED) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_UNCHECKED%>">未確認</label>&nbsp;
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_CHECKED%>" value="<%=P_CON_STATUS_CHECKED%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_CHECKED) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_CHECKED%>">確認済</label>
			
			<input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_REJECT%>" value="<%=P_CON_STATUS_REJECT%>" <% = cfCompareToChecked(apintDefaultStatus, P_CON_STATUS_REJECT) %> >
			<label for="rdoStatus_<%=P_CON_STATUS_REJECT%>">却下</label>			

            <label class="clsUpdateToriEndDateCheck" style="margin-left:10px;">
            <input type="checkbox" name="chkUpdateToriEndDateExcept" id="chkUpdateToriEndDateExcept" value="1" <% = cfCompareToChecked(apintDefaultUpdateToriEndDateExcept, 1)%>/>取扱終了日の更新を除く
            </label>
		</td>
	</tr>
	<!-- 仕入先名 -->
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_SHIIRESAKI %>" class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
			仕入先名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" colspan = "3" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per WaitTarget" size="5" multiple>
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" value="idTenpoSelector">
			<input type="hidden" id="idShiiresakiSelector_FlagRefineOnlyKigyo" value="<%=1 %>" ><!--企業のみで絞り込む-->
		</td>
	</tr>
	<!-- 対象期間 -->
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_TAISYOKIKAN %>" class="cell_header2" nowrap>
			対象期間
		</td>
		<td class="cell_field" colspan = "3" style="padding: 3px;">
			<%Call asSet_Date()%>
		</td>
	</tr>
	<!-- 食材ｺｰﾄﾞ -->	    
    <tr>
        <td id = "GuidSearch_<% = P_CON_GUIDANCE_SYOKUZAICODE %>" class="cell_header2" nowrap>
            企業食材コード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idSyokuzaiCodeText" class="left wrapTxtCodeFrom">
	    		<input type="text" class="txt_left ClearTarget" id="txtSyokuzaiCode_From" name="txtSyokuzaiCode_From" value="" style="ime-mode:disabled;" maxlength="13">
            </div>
            <div id="idSyokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
	    		<textarea id="txtSyokuzaiCode" name="txtSyokuzaiCode" style="width: 125px; height: 75px; ime-mode:disabled;"></textarea>
				<input type="hidden" id="hidSyokuzaiCodeMulti" name="hidSyokuzaiCodeMulti" value="">
            </div>
            <div id="idSyokuzaiCodeTextTo" class="left wrapTxtCodeTo">
                　～　
	    		<input type="text" class="txt_left ClearTarget txtDisabled " id="txtSyokuzaiCode_To" name="txtSyokuzaiCode_To" value="" style="ime-mode:disabled;" maxlength="13" disabled>
            </div>
            <div id="idSyokuzaiCodeShiteiMethod" class="left">
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_SINGLE) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_MULTI) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>">複数指定</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_FORWARD) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_RANGE) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>">範囲指定</label>
            </div>
        </td>
    </tr>
	<!-- 食材名称 -->	    
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>" class="cell_header2" nowrap>
			企業食材名称
		</td>
		<td class="cell_field" colspan = "3">
	    	＊<input type="text" class="txt_left ClearTarget" id="txtSyokuzaiName" style="width:300px;" name="txtSyokuzaiName" value="" maxlength="50">＊
		</td>
	</tr>
	<!-- 大分類名 -->	    
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_DAIBUNRUI %>" class="cell_header2" nowrap>
			大分類名
		</td>
		<td class="cell_field" colspan = "3">
	    	<select id="idDaibunruiSelector" class="WaitTarget" name="selDaibunrui" style="width:200px;" >
			</select>
			<input type="hidden" id="idDaibunruiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idDaibunruiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idDaibunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	<!-- 中分類名 -->	    
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_CHUBUNRUI %>" class="cell_header2" nowrap>
			中分類名
		</td>
		<td class="cell_field" colspan = "3">
	    	<select id="idChubunruiSelector" class="WaitTarget" name="selChubunrui" style="width:200px;" >
			</select>
			<input type="hidden" id="idChubunruiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idChubunruiSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idChubunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
			<input type="hidden" id="idChubunruiSelector_IdDaiBunrui" value="idDaibunruiSelector">
			<input type="hidden" id="idChubunruiSelector_FlagKeepSelected" value="1">
		</td>
	</tr>
	<!-- 表示順 -->
	<tr>
		<td id = "GuidSearch_<% = P_CON_GUIDANCE_SORT %>" class="cell_header2" nowrap>
			表示順
		</td>
		<td class="cell_field" colspan = "3" nowrap>
	    	<input type="radio" name="rdoSort" id="rdoSort_<%=P_CON_SORT_SHOKUZAICD%>" value="<%=P_CON_SORT_SHOKUZAICD%>" <% = cfCompareToChecked(apintDefaultSort, P_CON_SORT_SHOKUZAICD) %> >
			<label for="rdoSort_<%=P_CON_SORT_SHOKUZAICD%>">企業食材コード</label>&nbsp;
			
			<input type="radio" name="rdoSort" id="rdoSort_<%=P_CON_SORT_DAIBUNRUI%>" value="<%=P_CON_SORT_DAIBUNRUI%>" <% = cfCompareToChecked(apintDefaultSort, P_CON_SORT_DAIBUNRUI) %> >
			<label for="rdoSort_<%=P_CON_SORT_DAIBUNRUI%>">大分類</label>&nbsp;
			
			<input type="radio" name="rdoSort" id="rdoSort_<%=P_CON_SORT_DAIBUNRUI_CHUBUNRUI%>" value="<%=P_CON_SORT_DAIBUNRUI_CHUBUNRUI%>" <% = cfCompareToChecked(apintDefaultSort, P_CON_SORT_DAIBUNRUI_CHUBUNRUI) %> >
			<label for="rdoSort_<%=P_CON_SORT_DAIBUNRUI_CHUBUNRUI%>">大分類／中分類</label>&nbsp;
			
			<input type="radio" name="rdoSort" id="rdoSort_<%=P_CON_SORT_SHIIRESAKI%>" value="<%=P_CON_SORT_SHIIRESAKI%>" <% = cfCompareToChecked(apintDefaultSort, P_CON_SORT_SHIIRESAKI) %> >
			<label for="rdoSort_<%=P_CON_SORT_SHIIRESAKI%>">仕入先</label>&nbsp;
		</td>
	</tr>

	</table>
	<br>
	
	<table align="right">
	<!-- リセットボタン -->
	    <tr>
	        <td>
	            <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_right img_button" onclick="asInitialize(true);">
	        </td>
	    </tr>
	</table>
	
	</td></tr>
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
<!--ページ再表示判断用hidden項目-->
<input type="hidden" id="hidPageRedispFlg" name="hidPageRedispFlg" value = "0">

<input type="hidden" id="hidDefault_ShoriMode" name="hidDefault_ShoriMode" value = "<% cwStr(apintDefault_ShoriMode) %>" >	

<div id="divMeisai" style="height:auto;">
</div>

<!--食材承認表示用hidden項目-->
<form name="frmOpenTMF430" action="../../../food/tm_order/tmf430/default.asp" target="WindowTMF430" method="post">
    <input type ="hidden"  name = "hidKigyoCd"     value= "<% = aplngLogonKigyoCd%>" /> 
    <input type ="hidden"  name = "hidKigyoShokuzaiCd" />
    <input type ="hidden"  name = "hidShiiresakiCd"   />
    <input type ="hidden"  name = "hidGyoshaShokuzaiCd"/>
    <input type ="hidden"  name = "hidShokuzaiId"      />
    <input type ="hidden"  name = "hidTankaFlg"    />
    <input type ="hidden"  name = "hidShokuzaiStatus" value="5"  />
    <input type ="hidden"  name = "hidReadOnly"    value= "<% = apintDefault_ShoriMode%>" />
    <input type ="hidden"  name = "hidShoriMode"    />
    <input type ="hidden"  name = "hidStartMode" value="2"   />
</form>

<!--食の安心情報表示用hidden項目-->
<form name="frmOpenShohinInfo" action="../../../Safetyfood/fm/fmf020/default.asp" target="WindowShohinInfo" method="post" onsubmit="return false">
    <input type ="hidden"  name = "GyosyaCd"   />
    <input type ="hidden"  name = "HyojiFlg" value="2"/>
    <input type ="hidden"  name = "MakerCd"      />
    <input type ="hidden"  name = "MakerPrvCd" />
    <input type ="hidden"  name = "CmGoodsCd"    />
    <input type ="hidden"  name = "hidITFCode"    />
    <input type ="hidden"  name = "OwnRegistFlg"    />
    <input type ="hidden"  name = "hidflgSecretHin"    />
    <input type ="hidden"  name = "hidflgSecretKak"    />
</form>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%

'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
'食材情報検索レイヤー用
Call csCreateKigyoShokuzai_tmf420_SearchLayerHtml_Param(False)
'実行履歴レイヤー用
Call asCreateHtml_ExecuteHistroryLayer()
%>

<%
End Sub


Sub asSet_Date()
'************************************************************************
'*  関数名　　  : Sub asSet_Date() 
'*  機能概要　  : 検索条件部・対象期間の設定
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : デフォルト値 From：システム日付-1ヶ月+1日
'*                             To  ：システム日付
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
    Dim xTaisyoYear_From      'From年
    Dim xTaisyoMonth_From     'From月
    Dim xTaisyoDay_From       'From日
    Dim xTaisyoYear_To        'To年
    Dim xTaisyoMonth_To       'To月
    Dim xTaisyoDay_To         'To日
    
    Dim xYear_First			  'セレクトボックス・年最小値
    Dim xYear_Last			  'セレクトボックス・年最大値
    
    
    '--対象期間Fromの初期値（'システム日付-1ヶ月+1日）
    xTaisyoYear_From  = Year(Dateadd("m",-1,(Dateadd("d",1,Date()))))
    xTaisyoMonth_From = Month(Dateadd("m",-1,(Dateadd("d",1,Date()))))
    xTaisyoDay_From   = Day(Dateadd("m",-1,(Dateadd("d",1,Date()))))
    
    '--対象期間Toの初期値
    xTaisyoYear_To   = DatePart("yyyy",Date())	'システム年
    xTaisyoMonth_To  = DatePart("m",Date())		'システム月
    xTaisyoDay_To    = DatePart("d",Date())		'システム日
    
    xYear_First = DatePart("yyyy",dateadd("yyyy",-2,Date()))	'システム年 - 2年
	xYear_Last = DatePart("yyyy",Date())		'システム年
%>	

	    <!--年セット-->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="From_Year" name="From_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=xTaisyoYear_From%>"  onChange="afGetYoubi_From();">&nbsp;年
	    <% Else %>
	 	<select size="1" id="From_Year" name="From_Year" class="selNum4" onChange="afGetYoubi_From();">
	 	    <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFill(xTaisyoYear_From,4), null, false) %>
	 	</select>
	 	年
		<%End If %>
		
			
	    <!--月セット-->
	 	<select size="1" id="From_Month" name="From_Month" class="selNum2" onChange="afGetYoubi_From();">
	 	<% Call csMakeNumberListStep(1,12,1,2,cfZeroFill(xTaisyoMonth_From,2),null,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="From_Day" name="From_Day" class="selNum2" onChange="afGetYoubi_From();">
	 	<% Call csMakeNumberListStep(1,31,1,2,cfZeroFill(xTaisyoDay_From,2),null,false) %>
	 	</select>
	 	日
	 	<font id="From_Youbi"></font>&nbsp;
		<img id="idCalender_FromDate" name = "Calender_From" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender " alt="カレンダーを表示します" onclick="csSetCalender('From_Year', 'From_Month', 'From_Day', '対象期間From', null,afGetYoubi_From, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
		
		&nbsp;～&nbsp;
		
        <!--年セット-->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="To_Year" name="To_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=xTaisyoYear_To%>"  onChange="afGetYoubi_To();">&nbsp;年
	    <% Else %>
	 	<select size="1" id="To_Year" name="To_Year" class="selNum4" onChange="afGetYoubi_To();">
	 	    <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFill(xTaisyoYear_To,4), null, false) %>
	 	</select>
	 	年
		<%End If %>
		
			
	    <!--月セット-->
	 	<select size="1" id="To_Month" name="To_Month" class="selNum2" onChange="afGetYoubi_To();">
	 	<% Call csMakeNumberListStep(1,12,1,2,cfZeroFill(xTaisyoMonth_To,2),null,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="To_Day" name="To_Day" class="selNum2" onChange="afGetYoubi_To();">
	 	<% Call csMakeNumberListStep(1,31,1,2,cfZeroFill(xTaisyoDay_To,2),null,false) %>
	 	</select>
	 	日
	 	<font id="To_Youbi"></font>&nbsp;
		<img id="idCalender_ToDate" name = "Calender_To" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender " alt="カレンダーを表示します" onclick="csSetCalender('To_Year', 'To_Month', 'To_Day', '対象期間To', null,afGetYoubi_To, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">

<%
End Sub


Sub asCreateHtml_ExecuteHistroryLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ExecuteHistroryLayer()
'*  機能概要    : 実行履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
<div id="divExecuteHistoryLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTitleBox3_ta">
                <% If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then %>
                承認実行履歴
                <% Else %>
                確認実行履歴
                <% End If %>
            </div>
        </div>
    </div>
    <div style="text-align:right; margin-right:10px; margin-top:10px;">直近３日分を表示</div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_ExecuteHistrory" class="nodisp messageBlock" style="text-align: center; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_ExecuteHistrory" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_ExecuteHistrory">
    </div>
</div>

<%
End Sub
%>
