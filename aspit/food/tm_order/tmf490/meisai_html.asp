<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 14.04.15 食材却下 by 樋野
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤    
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<% If apblnConst_DebugMode = true Then %>
【prototype】▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:730px; padding:10px;">
	<table>
	<tr>
		<td style="width:90px;">利用者区分</td>
		<td style="width:120px;">
			<% = afGetComTypeConstName() %>
		</td>
		<td style="width:100px;">ログオン企業CD</td>
		<td style="width:120px;">
			<% = aplngLogonShiiresakiCd %>
		</td>
		<td style="width:90px;">ログオンユーザ</td>
		<td style="width:120px;">
			<% = apstrLogonUserId %>
		</td>
	</tr>
	</table>
</div>
<% End If %>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:720px">
<form name="frmJyoken" id="idFrmJyoken" action="../tmf490/default.asp" method="POST" target="_self" onsubmit="return false">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">

	<!-- 表示件数 -->
	<tr>
	    <td class="cell_header2" style="width:70px;" nowrap>
		    表示件数
		</td>
		<td class="cell_field" >
		    <select id="sel_MaxCount" class="selNum3" >
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>&nbsp;件
		</td>
	</tr>
	<!--検索条件-->
	<tr>
		<td class="cell_header2" rowspan = "7">
			<!--<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TestResult')">-->
				検索条件
			<!--</span>-->
		</td>
		<td class="cell_field">
			<input type="checkbox" name="chkShokuzai_TannkaUnMatch" id="chkShokuzai_TannkaUnMatch" value="1" >
		    <label for="chkShokuzai_TannkaUnMatch">単価ｱﾝﾏｯﾁ食材の表示</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field">
			<input type="checkbox" name="chkShokuzai_UnChecked" id="chkShokuzai_UnChecked" value="1"  >
			<label for="chkShokuzai_UnChecked"   >企業にて更新の食材で未確認の食材を表示</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field">
			<input type="checkbox" name="chkShokuzai_Approved" id="chkShokuzai_Approved" value="1" >
			<label for="chkShokuzai_Approved"  >企業にて承認済みの食材を表示</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field">
			<input type="checkbox" name="chkShokuzai_UnApproved" id="chkShokuzai_UnApproved" value="1" >
			<label for="chkShokuzai_UnApproved"  >企業にて未承認の食材を表示</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field" >
			<input type="checkbox" name="chkShokuzai_Rejected" id="chkShokuzai_Rejected" value="1">
			<label for="chkShokuzai_Rejected" >企業にて却下の食材を表示</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field" style="display:none;">
			<input type="checkbox" name="chkShokuzai_Pending" id="chkShokuzai_Pending" value="1">
			<label for="chkShokuzai_Pending">企業にて却下保留の食材を表示</label>
		</td>
	</tr>
	<tr>
	    <td class="cell_field">
			<input type="checkbox" name="chkShokuzai_TannkaFree" id="chkShokuzai_TannkaFree" value="1" >
			<label for="chkShokuzai_TannkaFree"  >単価０円の食材を表示</label>
		</td>
	</tr>
	<!--企業名-->
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
			企業名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field">
			<select id="idKigyoSelector" name="selKigyo" style="width:305px;">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
			<input type="hidden" id="idKigyoSelector_ValueType" value="0">
		</td>
	</tr>
	<!-- 大分類名 -->	    
	<tr>
		<td class="cell_header2" nowrap>
			大分類名
		</td>
		<td class="cell_field">
	    	<select id="idDaibunruiSelector" class="WaitTarget" name="selDaibunrui" style="width:305px;">
			</select>
			<input type="hidden" id="idDaibunruiSelector_InitValue"        value="<% = 0 %>">
			<input type="hidden" id="idDaibunruiSelector_FlagNoSelect"     value="2">
			<input type="hidden" id="idDaibunruiSelector_ValueType"        value="100">
			<input type="hidden" id="idDaibunruiSelector_IdKigyoSelect"    value="idKigyoSelector">
		    <input type="hidden" id="idDaibunruiSelector_FlagKeepSelected" value="1">
		</td>
	</tr>
	<!-- 中分類名 -->	    
	<tr>
		<td class="cell_header2" nowrap>
			中分類名
		</td>
		<td class="cell_field">
	    	<select id="idChubunruiSelector" class="WaitTarget" name="selChubunrui" style="width:305px;">
			</select>
			<input type="hidden" id="idChubunruiSelector_InitValue"        value="<% = 0 %>">
			<input type="hidden" id="idChubunruiSelector_FlagNoSelect"     value="2">
			<input type="hidden" id="idChubunruiSelector_ValueType"        value="100">
			<input type="hidden" id="idChubunruiSelector_IdKigyoSelect"    value="idKigyoSelector">
			<input type="hidden" id="idChubunruiSelector_IdDaiBunrui"      value="idDaibunruiSelector">
			<input type="hidden" id="idChubunruiSelector_FlagKeepSelected" value="1">
		</td>
	</tr>
	<!-- 食材ｺｰﾄﾞ -->	    
	<tr>
		<td class="cell_header2" nowrap>
			業者食材コード
		</td>
		<td class="cell_field" nowrap>
	    	<span  style="width: 130px;">
	    		<input type="text" class="txt_left" id="txtSyokuzaiCode_From" name="txtSyokuzaiCode_From" value="" style="ime-mode:disabled;" maxlength="13">
	    		<textarea id="txtSyokuzaiCode" name="txtSyokuzaiCode" style="width: 125px; height: 75px; ime-mode:disabled; display:none;"></textarea>
				<input type="hidden" id="hidSyokuzaiCodeMulti" name="hidSyokuzaiCodeMulti" value="">
	    	</span>
	       	<span style="vertical-align: top;">
	    		&nbsp;～&nbsp;
	    		<input type="text" class="txt_left txtDisabled " id="txtSyokuzaiCode_To" name="txtSyokuzaiCode_To" value="" style="ime-mode:disabled;" maxlength="13" disabled>
	    	
				<input type="radio" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_SINGLE) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
				<input type="radio" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_MULTI) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>">複数指定</label>
				<input type="radio" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_FORWARD) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
				<input type="radio" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>"
				<% = cfCompareToChecked(apintDefaultSearchKbn, P_CON_SEARCH_KUBUN_CODE_RANGE) %> >
				<label for="rdoSyokuzaiCode_<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>">範囲指定</label>
			</span>
		</td>
	</tr>
	<!-- 食材名称 -->	    
	<tr>
		<td class="cell_header2" nowrap>
			業者食材名称
		</td>
		<td class="cell_field" colspan = "3">
	    	＊<input type="text" class="txt_left " id="txtSyokuzaiName" style="width:300px;" name="txtSyokuzaiName" value="" maxlength="50">＊
		</td>
	</tr>
	<!-- 配送パターン -->
	<tr>
		<td class="cell_header2" nowrap>
			配送パターン
		</td>
		<td class="cell_field">
	    	<select id="idHaisouPatternSelector" class="WaitTarget" name="selHaisouPattern" style="width:200px;" >
			</select>
			<input type="hidden" id="idHaisouPatternSelector_InitValue"        value="<% = -999 %>">
			<input type="hidden" id="idHaisouPatternSelector_FlagNoSelect"     value="2">
			<input type="hidden" id="idHaisouPatternSelector_ValueType"        value="1">
			<input type="hidden" id="idHaisouPatternSelector_IdKigyoSelect"    value="idKigyoSelector">
			<input type="hidden" id="idHaisouPatternSelector_CouplingType"     value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>">
			<input type="hidden" id="idHaisouPatternSelector_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
	    </td>
	</tr>
	<!-- 対象期間 -->
	<tr>
	    <td class="cell_header2" nowrap>
	        対象期間
	    </td>
	    <td class="cell_field">
	    <%Call asSet_Date %>
	    </td>
	</tr>
	<!-- 取扱食材 -->
	<tr>
	    <td class="cell_header2" nowrap>
			取扱食材
		</td>
		<td class="cell_field">
		    <input type="radio" name="rdoToriatsukaiShokuzai" id="rdoToriatsukaiShokuzai_<%=P_CON_TORIATSUKAI_SHOKUZAI_ALL%>" value="<%=P_CON_TORIATSUKAI_SHOKUZAI_ALL%>"
		    <% = cfCompareToChecked(apintDefaultUseKbn, P_CON_TORIATSUKAI_SHOKUZAI_ALL) %> >
			<label for="rdoToriatsukaiShokuzai_<%=P_CON_TORIATSUKAI_SHOKUZAI_ALL%>">全て</label>
			<input type="radio" name="rdoToriatsukaiShokuzai" id="rdoToriatsukaiShokuzai_<%=P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW%>" value="<%=P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW%>"
			<% = cfCompareToChecked(apintDefaultUseKbn, P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW) %> >
			<label for="rdoToriatsukaiShokuzai_<%=P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW%>">取扱中</label>
			<input type="radio" name="rdoToriatsukaiShokuzai" id="rdoToriatsukaiShokuzai_<%=P_CON_TORIATSUKAI_SHOKUZAI_USE_END%>" value="<%=P_CON_TORIATSUKAI_SHOKUZAI_USE_END%>"
			<% = cfCompareToChecked(apintDefaultUseKbn, P_CON_TORIATSUKAI_SHOKUZAI_USE_END) %> >
			<label for="rdoToriatsukaiShokuzai_<%=P_CON_TORIATSUKAI_SHOKUZAI_USE_END%>">取扱終了</label>
		</td>
	</tr>
	</table>
    </form>
    
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ --> 
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" style="margin-top:5px; margin-left:550px">
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
	
	<input type="hidden" id="hidFoodCode_Multi" name="hidFoodCode_Multi">   <!--複数食材選択時のチェック処理で使用-->
	<input type="hidden" id="hidPageHoukou"     name="hidPageHoukou">       <!--ページ方向（Ajax受け渡し) -->
	<input type="hidden" id="hidMaxCount"       name="hidMaxCount">         <!--表示件数（Ajax受け渡し) -->
	<input type="hidden" id="hidPlayMode"       name="hidPlayMode">         <!--検索実行モード(0:検索実行押下 1:ダウンロード押下)-->
	<input type="hidden" id="hidWkFlg"          name="hidWkFlg">            <!--ワーク作成ﾌﾗｸﾞ(T/F)-->
	<input type="hidden" id="hidWkUpdateFlg"    name="hidWkUpdateFlg">      <!--ワーク更新ﾌﾗｸﾞ(T/F)-->
	<input type="hidden" id="hidShowMeisai"     name="hidShowMeisai">       <!--明細表示判断(0:明細非表示 1:明細表示)-->
	
	
	<%'CSVダウンロード用%>
    <form name="frmShokuzaiDownload" id="frmShokuzaiDownload" action="../tmf490/shokuzai_csvDownload.asp" method="POST" target="_self" onsubmit="return false">
	    <input type="hidden" name="hidLogName"	value="<% = apstrLogName %>" />     <!--ログ名-->
	    <input type="hidden" name="hidDateTime" value="<% = apstrDateTime %>" />    <!--作成日時-->
	    <input type="hidden" name="hidSelectKigyo">                                 <!--選択企業ｺｰﾄﾞ（選択無し=0）-->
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
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
 
End Sub


Sub asSet_Date()
'************************************************************************
'*  関数名　　  : Sub asSet_Date() 
'*  機能概要　  : 検索条件部・対象期間の設定
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : デフォルト値 空白
'*  更新履歴    : Rev 13.12.24 新規作成 by原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xTaisyoYear      '年
    Dim xTaisyoMonth     '月
    Dim xTaisyoDay       '日
    
    Dim xYear_First			  'セレクトボックス・年最小値
    Dim xYear_Last			  'セレクトボックス・年最大値
       
    '--対象期間Fromの初期値（'システム日付-1ヶ月）
    'xTaisyoYear  = Year(Dateadd("m",-1,Date()))
    'xTaisyoMonth = Month(Dateadd("m",-1,Date()))
    'xTaisyoDay   = Day(Dateadd("m",-1,Date()))
    
    '--対象期間Fromの初期値（空白）
    If apstrComType = CON_ASPIT Then
        xTaisyoYear  = ""
    Else
        xTaisyoYear  = 0
    End If
	xTaisyoMonth = 0
	xTaisyoDay   = 0
	
    xYear_First = DatePart("yyyy",dateadd("yyyy",-1,Date()))	'システム年 - 1年
	xYear_Last = DatePart("yyyy",dateadd("yyyy",+1,Date()))		'システム年 + 1年
%>	

	    <!--年セット-->
	    <% If apstrComType = CON_ASPIT Then %>
	    	<input type="text"  id="Taisyo_Year" name="Taisyo_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=xTaisyoYear%>"  onChange="afGetYoubi();">&nbsp;年
	    <% Else %>
	 	<select size="1" id="Taisyo_Year" name="Taisyo_Year" class="selNum4" onChange="afGetYoubi();">
	 	    <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFill(xTaisyoYear,4), 9999, false) %>
	 	</select>
	 	年
		<%End If %>
		
			
	    <!--月セット-->
	 	<select size="1" id="Taisyo_Month" name="Taisyo_Month" class="selNum2" onChange="afGetYoubi();">
	 	<% Call csMakeNumberListStep(1,12,1,2,cfZeroFill(xTaisyoMonth,2),99,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="Taisyo_Day" name="Taisyo_Day" class="selNum2" onChange="afGetYoubi();">
	 	<% Call csMakeNumberListStep(1,31,1,2,cfZeroFill(xTaisyoDay,2),99,false) %>
	 	</select>
	 	日
	 	<span id="Taisyo_Youbi"></span>&nbsp;
		<img id="idCalender" name = "Calender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender " alt="カレンダーを表示します" 
		onclick="csSetCalender('Taisyo_Year', 'Taisyo_Month', 'Taisyo_Day', '対象期間','',afGetYoubi, '<%=xYear_First %>', '<%=xYear_Last %>', 100, 180);">
        以降
  														
<%End Sub%>

