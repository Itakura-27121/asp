<!-- kensaku.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************

	'■検索条件
	Dim apintHyojiKensu			'--- 表示件数（5/10/15/20/25）
	Dim apintSetteiTani			'--- 設定単位（1:企業単位、2:業態単位、3:店舗単位）
	Dim apstrSelGyotai			'--- 業態選択
	Dim apstrSelTenpo			'--- 店舗選択
	Dim apstrSelHacchuBunrui	'--- 発注分類選択
	Dim apstrSelShiire			'--- 仕入先選択
	Dim apstrSelDaiBunrui		'--- 大分類選択
	Dim apstrSelChuBunrui		'--- 中分類選択
	Dim apstrSyokuzaiCd_From	'--- 食材ｺｰﾄﾞFrom
	Dim apstrSyokuzaiCd_To		'--- 食材ｺｰﾄﾞTo
	Dim apstrSyokuzaiCodeType   '--- 食材CD指定方法
	Dim apstrSyokuzaiName		'--- 食材名称
	Dim apstrSettei             '--- 設定


Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
	
	'■設定値が空の場合、初期値を設定
	'--- 表示件数（5/10/15/20/25）
	If CInt(cfNullToZero(Request("hidMeisaiHyojiKensu"))) <> 0 Then
		apintHyojiKensu = CInt(Trim(CStr(Request("hidMeisaiHyojiKensu"))))
	Else
		apintHyojiKensu = 10
	End If
	'--- 設定単位（1:企業単位、2:業態単位、3:店舗単位）
	If CInt(cfNullToZero(Request("hidSetteiTani"))) <> 0 Then
		apintSetteiTani = CInt(Trim(CStr(Request("hidSetteiTani"))))
	Else
		apintSetteiTani = 1
	End If
	'--- 業態選択
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSelGyotai"),""))) <> "" Then
		apstrSelGyotai = Trim(CStr(cfNullToDefault(Request("hidMeisaiSelGyotai"),"")))
	Else
		apstrSelGyotai = ""
	End If
	'--- 店舗選択
	If CInt(cfNullToZero(Request("hidMeisaiSelTenpo"))) <> 0 Then
		apstrSelTenpo = CInt(Trim(CStr(Request("hidMeisaiSelTenpo"))))
	Else
		apstrSelTenpo = 0
	End If
	'--- 発注分類選択
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSelHacchuBunrui"),""))) <> "" Then
		apstrSelHacchuBunrui = Trim(CStr(Request("hidMeisaiSelHacchuBunrui")))
	Else
		apstrSelHacchuBunrui = ""
	End If
	'--- 仕入先選択
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSelShiire"),""))) <> "" Then
		apstrSelShiire = Trim(CStr(Request("hidMeisaiSelShiire")))
	Else
		apstrSelShiire = ""
	End If
	'--- 大分類選択
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSelDaiBunrui"),""))) <> "" Then
		apstrSelDaiBunrui = Trim(CStr(Request("hidMeisaiSelDaiBunrui")))
	Else
		apstrSelDaiBunrui = ""
	End If
	'--- 中分類選択
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSelChuBunrui"),""))) <> "" Then
		apstrSelChuBunrui = Trim(CStr(Request("hidMeisaiSelChuBunrui")))
	Else
		apstrSelChuBunrui = ""
	End If
	'--- 食材ｺｰﾄﾞFrom
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSyokuzaiCd_From"),""))) <> "" Then
		apstrSyokuzaiCd_From = Trim(CStr(Request("hidMeisaiSyokuzaiCd_From")))
	Else
		apstrSyokuzaiCd_From = ""
	End If
	'--- 食材ｺｰﾄﾞTo
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSyokuzaiCd_To"),""))) <> "" Then
		apstrSyokuzaiCd_To = Trim(CStr(Request("hidMeisaiSyokuzaiCd_To")))
	Else
		apstrSyokuzaiCd_To = ""
	End If
	'--- 食材CD指定方法
	If CInt(cfNullToZero(Request("hidMeisaiSyokuzaiCodeType"))) <> 0 Then
		apstrSyokuzaiCodeType = CInt(Trim(CStr(Request("hidMeisaiSyokuzaiCodeType"))))
	Else
		apstrSyokuzaiCodeType = 0
	End If
	'--- 食材名称
	If Trim(CStr(cfNullToDefault(Request("hidMeisaiSyokuzaiName"),""))) <> "" Then
		apstrSyokuzaiName = Trim(CStr(Request("hidMeisaiSyokuzaiName")))
	Else
		apstrSyokuzaiName = ""
	End If
	'--- 設定
	If CInt(cfNullToZero(Request("hidMeisaiSettei"))) <> 0 Then
		apstrSettei = CInt(Trim(CStr(Request("hidMeisaiSettei"))))
	Else
		apstrSettei = 1
	End If
				 
End Sub

Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
	Dim xIdx

	Call asSetSearchItem()
%>
<br>
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self" method="POST" onsubmit="return false">
	<div id="divKensaku" class="divKensakuFrame" style="width:<%= P_CON_FRAME_WIDTH %>; <% if apstrPhase = P_CON_PHASE_UPDATE then %>display:none;<% end if %>">

	<table width="100%">
	<tr><td>

	<%'◆検索条件ヘッダ◆%>
		<table class="tbl_border" style="width:100%;">
		<colgroup>
			<col width="100px">
			<col >
		</colgroup>
		<tr>
			<td class="common_search_cell_header">表示件数</td>
			<td class="cell_field">
				<select id="selKensu" name="selKensu" class="selNum3">
				<%For xIdx = 5 To 25 Step 5%>
				<option value="<%= xIdx %>" <% If xIdx = Cint(apIntHyojiKensu) Then Response.Write "selected" %>><%= xIdx %></option>
				<%Next%>
				</select>&nbsp;件
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">設定単位</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSettingMode" id="rdoSettingMode_1" onclick='asjTaniChange(1)' <% If apintSetteiTani = 1 Then %> checked <% End If %>><label for="rdoSettingMode_1">企業単位</label>
				<input type="radio" value="2" name="rdoSettingMode" id="rdoSettingMode_2" onclick='asjTaniChange(2)' <% If apintSetteiTani = 2 Then %> checked <% End If %>><label for="rdoSettingMode_2">業態単位</label>
				<input type="radio" value="3" name="rdoSettingMode" id="rdoSettingMode_3" onclick='asjTaniChange(3)' <% If apintSetteiTani = 3 Then %> checked <% End If %>><label for="rdoSettingMode_3">店舗単位</label>
			</td>
		</tr>
		<tr id="areaGyotai" class="nodisp">
			<td class="common_search_cell_header">業態名</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Gyotai_InitValue" name="Select_Gyotai_InitValue" value="<%= apstrSelGyotai %>">
				<input type="hidden" id="idSelect_Gyotai_FlagNoSelect" name="Select_Gyotai_FlagNoSelect" value="0">
				<select id="idGyotaiSelector" name="selGyotaiList" class="sel_100per"></select>
			</td>
		</tr>
		<tr id="areaTenpo" class="nodisp">
			<td class="cell_header_search TenpoSearchAreaOpener">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrSelTenpo %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
				<select id="idTenpoSelector" name="selTenpoList" class="sel_100per"></select>
			</td>
		</tr>
		</table>

	<%'◆検索条件食材絞込み◆%>
		<table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">
		<colgroup>
			<col width="100px">
			<col >
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">食材絞込み</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">発注分類</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_HacchuBunrui_InitValue"    name="Select_HacchuBunrui_InitValue"    value="<%= apstrSelHacchuBunrui %>">
				<input type="hidden" id="idSelect_HacchuBunrui_FlagNoSelect" name="Select_HacchuBunrui_FlagNoSelect" value="1">
				<select id="idHacchuBunruiSelector" name="selHacchuBunruiList" class="sel_100per"></select>
			</td>
		</tr>
		<tr>
			<td class="cell_header_search ShiiresakiSearchAreaOpener">仕入先
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgShiireSakiSearch" class="img_button" width="20px" height="20px"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Shiiresaki_InitValue" name="Select_Shiiresaki_InitValue" value="<%= apstrSelShiire %>">
				<input type="hidden" id="idSelect_Shiiresaki_FlagNoSelect" name="Select_Shiiresaki_FlagNoSelect" value="1">
				<select id="idShiiresakiSelector" name="selShiireList" class="sel_100per"></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">大分類</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_DaiBunrui_InitValue"    name="Select_DaiBunrui_InitValue"    value="<%= apstrSelDaiBunrui %>">
				<input type="hidden" id="idSelect_DaiBunrui_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="1">
				<select id="idDaiBunruiSelector" name="selDaiBunruiList" class="sel_100per"></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">中分類</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_ChuBunrui_InitValue"    name="Select_ChuBunrui_InitValue"    value="<%= apstrSelChuBunrui %>">
				<input type="hidden" id="idSelect_ChuBunrui_FlagNoSelect" name="Select_ChuBunrui_FlagNoSelect" value="1">
				<select id="idChuBunruiSelector" name="selChuBunruiList" class="sel_100per"></select>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">食材CD</td>
			<td class="cell_field">
				<input type="text" id="txtSyokuzaiCD_From" name="txtSyokuzaiCD_From" class="txtNum13" maxlength="13" value="<%= apstrSyokuzaiCd_From %>">
				　～　
				<input type="text" id="txtSyokuzaiCD_To" name="txtSyokuzaiCD_To" class="txtNum13 txtDisabled" maxlength="13" value="<%= apstrSyokuzaiCd_To %>">
				<input type="radio" name="rdoSearchSyokuzai_CodeType" id="rdoSearchSyokuzai_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" 
				   <% If apstrSyokuzaiCodeType = "0" Then %> checked <% End If %>>
				<label for="rdoSearchSyokuzai_CodeType_0">値指定</label>
				<input type="radio" name="rdoSearchSyokuzai_CodeType" id="rdoSearchSyokuzai_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)"
				   <% If apstrSyokuzaiCodeType = "1" Then %> checked <% End If %>>
				<label for="rdoSearchSyokuzai_CodeType_1">範囲指定</label>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">食材名称</td>
			<td class="cell_field">
				＊<input type="text" id="txtSyokuzaiName" name="txtSyokuzaiName" style="width:93%" maxlength="50" value="<%= apstrSyokuzaiName %>">＊
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">設定</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSettei" id="rdoSettei_1" <% If apstrSettei = 1 Then %> checked <% End If %>><label for="rdoSettei_1">設定済</label>
				<input type="radio" value="2" name="rdoSettei" id="rdoSettei_2" <% If apstrSettei = 2 Then %> checked <% End If %>><label for="rdoSettei_2">未設定</label>
				<input type="radio" value="3" name="rdoSettei" id="rdoSettei_3" <% If apstrSettei = 3 Then %> checked <% End If %>><label for="rdoSettei_3">全件</label>
			</td>
		</tr>
		</table>

	</td></tr>
	<tr><td>

		<%' ﾘｾｯﾄﾎﾞﾀﾝ %>
		<table align="right">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button" onclick="asjSearchMaster_Clear();">
			</td>
		</tr>
		</table>

	</td></tr>
	</table>	
	</div>
	<%
	'共通隠し項目作成
	Call asMakeCommonHiddenHTML()
	%>
</form>
<%
End Sub


Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: HTML文作成(隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
%>	
	<input type="hidden" id="idhidPageIndex"               name="hidPageIndex"         value="0">
	<input type="hidden" id="idhidKensakuSearchTime"       name="hidKensakuSearchTime" value="0">
	<input type="hidden" id="idhidPhase"                   name="hidPhase"             value="<%= apstrPhase %>">
	
	<%' 検索条件hidden項目 %>
	<input type="hidden" id="idhidHyojiKensu"              name="hidHyojiKensu"        value="<%= apintHyojiKensu %>">
	<input type="hidden" id="idhidSetteiTani"              name="hidSetteiTani"        value="<%= apintSetteiTani %>">
	<input type="hidden" id="idhidSelGyotai"               name="hidSelGyotai"         value="<%= apstrSelGyotai %>">
	<input type="hidden" id="idhidSelTenpo"                name="hidSelTenpo"          value="<%= apstrSelTenpo %>">
	<input type="hidden" id="idhidSelHacchuBunrui"         name="hidSelHacchuBunrui"   value="<%= apstrSelHacchuBunrui %>">
	<input type="hidden" id="idhidSelShiire"               name="hidSelShiire"         value="<%= apstrSelShiire %>">
	<input type="hidden" id="idhidSelDaiBunrui"            name="hidSelDaiBunrui"      value="<%= apstrSelDaiBunrui %>">
	<input type="hidden" id="idhidSelChuBunrui"            name="hidSelChuBunrui"      value="<%= apstrSelChuBunrui %>">
	<input type="hidden" id="idhidSyokuzaiCd_From"         name="hidSyokuzaiCd_From"   value="<%= apstrSyokuzaiCd_From %>">
	<input type="hidden" id="idhidSyokuzaiCd_To"           name="hidSyokuzaiCd_To"     value="<%= apstrSyokuzaiCd_To %>">
	<input type="hidden" id="idhidSyokuzaiCodeType"        name="hidSyokuzaiCodeType"  value="<%= apstrSyokuzaiCodeType %>">
	<input type="hidden" id="idhidSyokuzaiName"            name="hidSyokuzaiName"      value="<%= apstrSyokuzaiName %>">
	<input type="hidden" id="idhidSettei"                  name="hidSettei"            value="<%= apstrSettei %>">
	
	<%' 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
<%	'セッションチェック用hidden
	Call csSessionCheck_hiddenHtml()

End Sub
%>