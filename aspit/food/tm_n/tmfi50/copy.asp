<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev12.11.7 copy.asp -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="copy_js.asp"-->
<!--#INCLUDE FILE="include.asp"-->
<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: copy.asp
'*  機能概要　: 複写登録画面
'*  備考　　　:
'*  更新履歴　: Rev12.11.7 新規作成 by 井上
'************************************************************************

'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_SUBTITLE   = "複写登録"	'--- タイトル

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apintFcKbn					'FC区分

Dim apstrSelGyotai			'--- 業態選択
Dim apstrSelTenpo			'--- 店舗選択

Dim apMotoKensu_Tbl()		'--- 複写元件数データ

Dim apintCopyMotoSetteiTani
Dim apstrSettei

Dim apstrKiten
Dim aplngKigyoCd
Dim apstrLogonId

	'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	Call csIncludeGyotaiSelectHeader()
	Call csIncludeTenpoSelectHeader()
	Call csIncludeGyotaiSelectCopySakiHeader()
	Call csIncludeTenpoSelectCopySakiHeader()
	Call csIncludeTenpoCopyMotoSecondSearchHeader()
	Call csIncludeTenpoCopySakiSecondSearchHeader()

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
Dim objBASP
Dim xIdx

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
		
	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	aplngKigyoCd	    = Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apintFcKbn			= CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrLogonId		= Session("LogonId")				   'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrKiten          = Trim(cstr(Request("KitenDay")))
	
	'初期値
	apintCopyMotoSetteiTani = 1
	apstrSelGyotai = "0"
	apstrSelTenpo = "0"
		
	Call asMakehtml

	'■個別JavaScript関数呼出
	Call asCreateJavascriptForCopy()

End Sub

Sub asMakehtml()
'************************************************************************
'*	関数名			: Sub asMakehtml
'*	機能概要		: Html作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************
%>

<form name="frmKensaku_Copy" id="idFrmKensaku_Copy">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><%= P_CON_SUBTITLE %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
		<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>"	 id="imgRegistration_Copy" alt="登録" class="img_right img_button img_nodisp">
	</div>
	
	<div id="divCopyMotoInfo">
		<table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth">
		<colgroup>
			<col width="80px">
			<col >
		</colgroup>
		<tr>
			<td class="sub_cell_header common_search_cell_title" colspan="2">■複写元</td>
		</tr>
		<tr id="areaCopyMotoSettingMode">
			<td class="sub_cell_header">設定単位</td>
			<td class="sub_cell_field">
				<input type="radio" value="1" name="rdoCopyMotoSettingMode" id="rdoCopyMotoSettingMode_1" onclick='asjCopyMotoTaniChange(1)' <% If apintCopyMotoSetteiTani = 1 Then %> checked <% End If %>><label for="rdoCopyMotoSettingMode_1">企業</label>
				<input type="radio" value="2" name="rdoCopyMotoSettingMode" id="rdoCopyMotoSettingMode_2" onclick='asjCopyMotoTaniChange(2)' <% If apintCopyMotoSetteiTani = 2 Then %> checked <% End If %>><label for="rdoCopyMotoSettingMode_2">業態</label>
				<input type="radio" value="3" name="rdoCopyMotoSettingMode" id="rdoCopyMotoSettingMode_3" onclick='asjCopyMotoTaniChange(3)' <% If apintCopyMotoSetteiTani = 3 Then %> checked <% End If %>><label for="rdoCopyMotoSettingMode_3">店舗</label>
			</td>
		</tr>
		<!-- 業態名 -->
		<tr id="areaCopyMotoGyotai" style="display:none">		
			<td class="sub_cell_header">業態名</td>
			<td class="sub_cell_field">
				<input type="hidden" id="idSelectCopyMoto_Gyotai_InitValue" name="SelectCopyMoto_Gyotai_InitValue" value="<%= apstrSelGyotai %>">
				<input type="hidden" id="idSelectCopyMoto_Gyotai_FlagNoSelect" name="SelectCopyMoto_Gyotai_FlagNoSelect" value="0">
				<select id="idCopyMotoGyotaiSelector" name="selCopyMotoGyotaiList" class="sel_100per"></select>
			</td>
		</tr>
		<!-- 店舗名 -->
		<tr id="areaCopyMotoTenpo" style="display:none">
			<td class="cell_header_search TenpoCopyMotoSecondSearchAreaOpener">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px"></td>
			<td class="sub_cell_field">
				<input type="hidden" id="idSelectCopyMoto_Tenpo_InitValue" name="SelectCopyMoto_Tenpo_InitValue" value="<%= apstrSelTenpo %>">
				<input type="hidden" id="idSelectCopyMoto_Tenpo_FlagNoSelect" name="SelectCopyMoto_Tenpo_FlagNoSelect" value="0">
				<select id="idCopyMotoTenpoSelector" name="selCopySakiTenpoList" class="sel_100per"></select>
			</td>
		</tr>
		</table>
	</div>
	
	<div id="divKensakuJouken">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<colgroup>
			<col width="80px">
			<col >
		</colgroup>
		<tr>
			<td class="sub_cell_header common_search_cell_title" colspan="2">■複写先</td>
		</tr>
		<tr>
			<td class="sub_cell_header">表示件数</td>
			<td class="sub_cell_field">
				<select class="selNum2" id="selDisplayCount_Copy">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header">複写方法</td>
			<td class="sub_cell_field">
				<input type="radio" name="rdoCopySakiFukusyaHoho" id="rdoCopySakiFukusyaHoho_0" value="0" checked>
				<label for="rdoCopySakiFukusyaHoho_0">内容確認後複写</label>
				<input type="radio" name="rdoCopySakiFukusyaHoho" id="rdoCopySakiFukusyaHoho_1" value="1">
				<label for="rdoCopySakiFukusyaHoho_1">一括複写</label>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header">設定単位</td>
			<td class="sub_cell_field">
				<input type="radio" name="rdoCopySakiSettingMode" id="rdoCopySakiSettingMode_2" value="2" onclick="asjCopySakiTaniChange(2)" checked>
				<label for="rdoCopySakiSettingMode_2">業態</label>
				<input type="radio" name="rdoCopySakiSettingMode" id="rdoCopySakiSettingMode_3" value="3" onclick="asjCopySakiTaniChange(3)">
				<label for="rdoCopySakiSettingMode_3">店舗</label>
			</td>
		</tr>

		<!-- 業態名 -->
		<tr id="areaCopySakiGyotai" style="display:none">
			<td class="sub_cell_header" style="height:100px">業態名
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelectCopySaki_Gyotai_InitValue"	name="SelectCopySaki_Gyotai_InitValue"	   value="<%= apstrSelGyotai %>">
				<input type="hidden" id="idSelectCopySaki_Gyotai_FlagNoSelect" name="SelectCopySaki_Gyotai_FlagNoSelect" value="1">
				<select id="idCopySakiGyotaiSelector" name="selCopySakiGyotaiList" style="width:397px" multiple size="7" ></select>
			</td>
		</tr>
		<!-- 店舗名 -->
		<tr id="areaCopySakiTenpo" style="display:none">
			<td class="cell_header_search TenpoCopySakiSecondSearchAreaOpener">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px"></td>
			</td>
			<td class="sub_cell_field">
				<input type="hidden" id="idSelectCopySaki_Tenpo_InitValue" name="SelectCopySaki_Tenpo_InitValue" value="<%= apstrSelTenpo %>">
				<input type="hidden" id="idSelectCopySaki_Tenpo_FlagNoSelect" name="SelectCopySaki_Tenpo_FlagNoSelect" value="1">
				<select id="idCopySakiTenpoSelector" name="selCopySakiTenpoList" style="width:397px" multiple size="7"></select>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header">設定</td>
			<td class="sub_cell_field">
				<input type="radio" name="rdoCopySakiSettei" id="rdoCopySakiSettei_1" value="1">
				<label for="rdoCopySakiSettei_1">設定済</label>
				<input type="radio" name="rdoCopySakiSettei" id="rdoCopySakiSettei_2" value="2" checked>
				<label for="rdoCopySakiSettei_2">未設定</label>
				<input type="radio" name="rdoCopySakiSettei" id="rdoCopySakiSettei_3" value="3">
				<label for="rdoCopySakiSettei_3">全件</label>
			</td>
		</tr>
		</table>
	</div>
	<div id="divKensakuReset" style="margin-top: 10px;margin-bottom: 0px">
		<table width="510px">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSearch_Copy" alt="検索" class="img_right img_button">
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				 onclick="frmKensaku_Copy.reset();asjIntialize();">
			</td>
		</tr>
		</table>
	</div>

	<div id="divKensakuKekka" style="display:none">
	</div>
	<div id="divAll" style="margin-top: 10px;margin-bottom: 0px;display:none">
		<table width="510px">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" id="imgAll_Copy" class="img_right img_button" alt="全選択" onclick="asjSelectAll_Copy();">
				<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" id="imgAllCancel_Copy" class="img_right img_button" alt="全選択解除" onclick="asjSelectAllCancel_Copy();">
			</td>
		</tr>
		</table>
	</div>

	
	<div id="divCopyMessage" style="display:none">
	</div>
	
	<input type="hidden" id="hidCopyTarget">
	
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelectCopySaki_Common_KitenDay"	   name="Select_Common_KitenDay"	 value="<%= apstrKiten%>">
	<input type="hidden" id="idSelectCopySaki_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelectCopySaki_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelectCopySaki_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">	
	
	<input type="hidden" id="idSelectCopySaki_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9">
	<input type="hidden" id="idSelectCopySaki_Common_FormId"	   name="Select_Common_FormId"		 value="idFrmKensaku_Copy">

</form>
<%
End Sub
%>
