<!-- configWarningDetailsSelect_html.asp -->
<%
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarningDetails_html.asp
'*  機能概要	: 勤怠ポータル（環境設定（警告詳細選択））
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 新規作成 by 藤本
'*  	        : Rev 14.12.18 検索と入力リセットのボタン位置入替 by 内田
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<%
Sub asConfigWarningDetailsSelectHtml()
'************************************************************************
'*  関数名		: Sub asConfigWarningDetailsSelectHtml() 
'*  機能概要	: 警告詳細設定画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 新規作成 by 藤本
'*  	        : Rev 14.12.18 検索と入力リセットのボタン位置入替 by 内田
'************************************************************************
Dim xStr
Dim xIdx
Dim xIdx2
Dim xMaxlength
Dim xValue1
Dim xValue2
Dim xCol1
Dim xCol2
Dim xintDetailsSelect_FcMode

	If( apintPortal_FcMode = 2 )Then  'ｻﾞｰ企業の場合は、本部ログインとする。
		xintDetailsSelect_FcMode = 0
	Else
		xintDetailsSelect_FcMode = apintPortal_FcMode
	End If

%>
<form name="frmConfigWaningDetailsSelect" id="frmConfigWaningDetailsSelect" method="POST">
	<div id="idConfigWaningDetailsSelectMain" class="divKensakuFrame">
		<table width="750px" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="15%" />
				<col width="85%" />
			</colgroup>
			<tr>
				<td class="cell_header" nowrap>表示件数</td>
				<td class="cell_field" nowrap>
					<select id="selSearch_DispMaxCnt" name="selSearch_DispMaxCnt" style="width:42px;">
						<% If( cfNullToDefault(CStr(request("hidWarningDetailSelectToConfigSenniFlag")),0) = 1 )Then %>
						    <option value="5"  <%= cfCompareToSelected(cfNullToDefault(CStr(Request("selSearch_DispMaxCnt")),P_CON_DISP_KENSU_INIT), "5") %>  >5</option>
						    <option value="10" <%= cfCompareToSelected(cfNullToDefault(CStr(Request("selSearch_DispMaxCnt")),P_CON_DISP_KENSU_INIT), "10") %> >10</option>
						    <option value="15" <%= cfCompareToSelected(cfNullToDefault(CStr(Request("selSearch_DispMaxCnt")),P_CON_DISP_KENSU_INIT), "15") %> >15</option>
						    <option value="20" <%= cfCompareToSelected(cfNullToDefault(CStr(Request("selSearch_DispMaxCnt")),P_CON_DISP_KENSU_INIT), "20") %> >20</option>
						    <option value="25" <%= cfCompareToSelected(cfNullToDefault(CStr(Request("selSearch_DispMaxCnt")),P_CON_DISP_KENSU_INIT), "25") %> >25</option>
						<% Else %>
						    <option value="5"   >5</option>
						    <option value="10"  >10</option>
						    <option value="15" selected >15</option>
						    <option value="20"  >20</option>
						    <option value="25"  >25</option>
						<% End If %>
					</select><span style="padding-left:10px">件</span>
				</td>
			</tr>
			<% If( apstrLogName <> "TBF001" )Then %>
				<tr>
					<td class="cell_header" nowrap>業態名</td>
					<td class="cell_field" nowrap>
						<select id="idGyotaiSelector" name="idGyotaiSelector" style="width:100%">
						</select>
					</td>
				</tr>
			<% Else %>
				<tr>
					<td nowrap width="100px" class="cell_header">企業(R)</td>
					<td nowrap class="cell_field">
						<input type="hidden" id="idSelect_Kigyo_InitValue"		name="Select_Kigyo_InitValue"	value="<%=cfNullToDefault(Request("hidKigyoCd"),"0")%>">
						<input type="hidden" id="idSelect_Kigyo_FlagNoSelect"	name="Select_Kigyo_FlagNoSelect"	value="0">
						<select id="idKigyoSelector" name="selTenpo" style="WIDTH:270px;"></select>
					</td>
				</tr>
			<% End If %>
			<tr>
				<td class="cell_header" nowrap>店舗CD</td>
				<td class="cell_field" colspan="3" nowrap>
					<input type="text" id="txtSearch_TenpoCodeFrom" name="txtSearch_TenpoCodeFrom" class="txtNum4" maxlength="4" value="<%=CStr(Request("txtSearch_TenpoCodeFrom"))%>"/>
					～
					<input type="text" id="txtSearch_TenpoCodeTo" name="txtSearch_TenpoCodeTo" class="txtNum4 txtDisabled" maxlength="4" disabled value="<%=CStr(Request("txtSearch_TenpoCodeTo"))%>"/>
					<input type="radio" name="rdoSearch_TenpoCodeType" id="rdoSearch_TenpoCodeType_<% = G_CON_SHITEI_METHOD_VALUE %>" value="<% = G_CON_SHITEI_METHOD_VALUE %>" 
					<%= cfCompareToChecked(cfNullToDefault(CStr(Request("rdoSearch_TenpoCodeType")),G_CON_SHITEI_METHOD_VALUE),G_CON_SHITEI_METHOD_VALUE) %> onClick="asChangeTenpoCodeShiteiMethod();">
					<label for="rdoSearch_TenpoCodeType_<% = G_CON_SHITEI_METHOD_VALUE %>">値指定</label>
					<input type="radio" name="rdoSearch_TenpoCodeType" id="rdoSearch_TenpoCodeType_<% = G_CON_SHITEI_METHOD_RANGE %>" value="<% = G_CON_SHITEI_METHOD_RANGE %>"
					<%= cfCompareToChecked(cfNullToDefault(CStr(Request("rdoSearch_TenpoCodeType")),G_CON_SHITEI_METHOD_VALUE),G_CON_SHITEI_METHOD_RANGE) %> onClick="asChangeTenpoCodeShiteiMethod();">
					<label for="rdoSearch_TenpoCodeType_<% = G_CON_SHITEI_METHOD_RANGE %>">範囲指定</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header" nowrap>店舗名</td>
				<td class="cell_field" colspan="3" nowrap>
					<input type="text" id="txtSearch_TenpoName" name="txtSearch_TenpoName" style="width:170px;" maxlength="50" value="<%=CStr(Request("txtSearch_TenpoName"))%>"/>
					<input type="radio" name="rdoSearch_TenpoNameType" id="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>" value="<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>"
					<%= cfCompareToChecked(cfNullToDefault(CStr(Request("rdoSearch_TenpoNameType")),G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH),G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>>
					<label for="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>">部分一致</label>
					<input type="radio" name="rdoSearch_TenpoNameType" id="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>" value="<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>"
					<%= cfCompareToChecked(cfNullToDefault(CStr(Request("rdoSearch_TenpoNameType")),G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH),G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>>
					<label for="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>">完全一致</label>
					<input type="radio" name="rdoSearch_TenpoNameType" id="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>" value="<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>"
					<%= cfCompareToChecked(cfNullToDefault(CStr(Request("rdoSearch_TenpoNameType")),G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH),G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>>
					<label for="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>">前方一致</label>
					<input type="radio" name="rdoSearch_TenpoNameType" id="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>" value="<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>"
					<%= cfCompareToChecked(cfNullToDefault(CStr(Request("rdoSearch_TenpoNameType")),G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH),G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>>
					<label for="rdoSearch_TenpoNameType_<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>">後方一致</label>
				</td>
			</tr>
		</table>
		<%
		'ボタン
		%>
		<div id="search_pattern_divButtonBlock" style="width: 100%; margin-top:10px;">
		    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button" />
		    <img src="<%=G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button img_right"  onclick="afClickResetButton();">
		</div>
	</div>
	
	<%
	'--------------------------------------------------
	' メッセージ表示部
	'--------------------------------------------------
	%>
	<div id="idCommonMessageBlock" style="display:none; margin-top:180px; margin-bottom:180px;">
		<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center; line-height:15px;"></div>
	</div>
	
	<%
	'--------------------------------------------------
	' 明細表示部
	'--------------------------------------------------
	%>
	<div id="divMeisai" style="height:auto;margin-top:15px">
	</div>
	
	<%
	'--------------------------------------------------
	' 【POPUP】警告詳細パターン選択 説明文表示
	'--------------------------------------------------
	%>
	<div id="divPatternSelectSetumeiPopUpArea" class="divPatternSelectSetumeiPopUpArea PopupWrapper" style="top:100px;">
	</div>
	
	<%
	'待ち画像
	Call csCommonAjaxWaitHtml()
	%>

	
	<%
	'■hidden項目
	%>
	<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />
	
	<input type="hidden" name="hidDispMode"	value="8">
	<input type="hidden" name="hidSubPhase" id="hidSubPhase">

	<input type="hidden" id="hidConfig_WarningFlg"	name="hidConfig_WarningFlg" value="<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>">
	<input type="hidden" id="hidKitenDay"			name="hidKitenDay"			value="<%= apstrMeisai_KitenDay %>">
	<input type="hidden" id="hidNendoStartDay"		name="hidNendoStartDay"		value="<%= apstrNendoStartDay %>">

	<input type="hidden" name="hidKigyoCd_Warn"	 id="hidKigyoCd_Warn"	value="<%= apstrKigyoCD_Warn %>">
	<input type="hidden" name="hidReturnWarningDetailSelectToConfigSenniFlag" id="hidReturnWarningDetailSelectToConfigSenniFlag" value="<%=Request("hidWarningDetailSelectToConfigSenniFlag")%>">
	<input type="hidden" name="hidReturnIntCurrentPage" id="hidReturnIntCurrentPage" value="<%=cfNullToDefault(CStr(Request("intCurrentPage")),"1")%>">
	<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
	<input type="hidden" id="intMeisaiDisplayCount" name="intMeisaiDisplayCount" value="<%=CStr(Request("selSearch_DispMaxCnt"))%>">
	<input type="hidden" id="strWorkCreateDate"		value="<% = CStr(Request("strWorkCreateDate")) %>" />
	<input type="hidden" id="lngRecordCnt"			value="<% = CStr(Request("selSearch_DispMaxCnt")) %>" />
	<input type="hidden" id="hidCurrentPage"		value="<% = CStr(Request("intCurrentPage")) %>" />
	<input type="hidden" id="hidMaxPage"			value="<% = 0 %>" />
	<input type="hidden" id="strSourceId" />
	<input type="hidden" id="hidConfig_WarningFlg" name="hidConfig_WarningFlg" value="<%=cfNullToDefault(CStr(Request("hidConfig_WarningFlg")),"1")%>" >
	<input type="hidden" id="hidSelect_KigyoName" name="hidSelect_KigyoName" value="" >
	<input type="hidden" id="DetailsDispLinKClickedFlg" name="DetailsDispLinKClickedFlg" value="0" />
	<input type="hidden" id="DetailsDispLinKClickedObjId" name="DetailsDispLinKClickedObjId" value="" />
	
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->

	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"          value="<%=xintDetailsSelect_FcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd"  value="<%=apstrPortal_LogonKigyoCD%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"   value="<%=apstrPortal_UserID%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"    value="9">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"      value="<%=apstrMeisai_KitenDay%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd"  value="0">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="frmConfigWaningDetails">
	<input type="hidden" id="idSelect_Gyotai_InitValue"    name="idSelect_Gyotai_InitValue"   value="<%=cfNullToDefault(CStr(Request("idGyotaiSelector")),0)%>">
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
</form>
<form name="frmSubmitWarningDetailsHidden" id="frmSubmitWarningDetailsHidden" action="portal.asp" method="POST">

<input type="hidden" id="hidWarningDetailSelectToConfigSenniFlag" name="hidWarningDetailSelectToConfigSenniFlag" value="0">
<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" value="">
<input type="hidden" id="hidPatternCD" name="hidPatternCD" value="">
<input type="hidden" id="intCurrentPage" name="intCurrentPage" value="">
<input type="hidden" id="strWorkCreateDate" name="strWorkCreateDate" value="">
<input type="hidden" id="selSearch_DispMaxCnt" name="selSearch_DispMaxCnt" value="">
<input type="hidden" id="idGyotaiSelector" name="idGyotaiSelector" value="<%=cfNullToDefault(CStr(Request("idGyotaiSelector")),0)%>">
<input type="hidden" id="txtSearch_TenpoCodeFrom" name="txtSearch_TenpoCodeFrom" value="">
<input type="hidden" id="txtSearch_TenpoCodeTo" name="txtSearch_TenpoCodeTo" value="">
<input type="hidden" id="rdoSearch_TenpoCodeType" name="rdoSearch_TenpoCodeType" value="1">
<input type="hidden" id="txtSearch_TenpoName" name="txtSearch_TenpoName" value="">
<input type="hidden" id="rdoSearch_TenpoNameType" name="rdoSearch_TenpoNameType" value="1">
<input type="hidden" id="hidDispMode" name="hidDispMode" value="7">
<input type="hidden" id="hidConfig_WarningFlg" name="hidConfig_WarningFlg" value="<%=cfNullToDefault(CStr(Request("hidConfig_WarningFlg")),"1")%>" >
<input type="hidden" id="hidKitenDay" name="hidKitenDay" value="<%=apstrMeisai_KitenDay%>" >
<input type="hidden" id="hidNendoStartDay" name="hidNendoStartDay" value="<%=apstrNendoStartDay%>" >

<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>
