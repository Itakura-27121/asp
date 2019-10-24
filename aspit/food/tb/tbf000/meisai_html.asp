<!-- Rev 12.9.4 meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asMeisaiHtml()
'************************************************************************
'*  関数名		: Sub asMeisaiHtml() 
'*  機能概要	: 明細画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'*              : Rev 15.8.10  No15-035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<%'******* 企業・店舗セレクト *******%>
<div id="idKigyoTenpoSelectWrapper">
	<table>
	<%'企業セレクト%>
	<%If apintPortal_FcMode = 1 Or apintPortal_FcMode = 2 Then%>
	<tr>
		<td class="cell_header cell_select_header">
			<%If apintPortal_FcMode = 1 Then%>
			企業名(R)
			<%Else%>
			企業名(E)
			<%End If%>
		</td>
		<td class="cell_field cell_select_field">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			</select>
		</td>
		<%If apstrPortal_BackFlag = "1" Then%>
		<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apstrPortal_BackArray(1)%>">
		<%End If%>
	</tr>
	<%End If%>
	<%'店舗セレクト%>
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	<input type="hidden" id="idTenpoPortalSelector" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>">
	<%Else%>
	<tr>
		<td class="cell_header_search cell_select_header TenpoPortalSearchAreaOpener">
			出力店舗<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" id="idSearch_TenpoPortal_LayerTop"  name="Search_TenpoPortal_LayerTop"  value="100">
			<input type="hidden" id="idSearch_TenpoPortal_LayerLeft" name="Search_TenpoPortal_LayerLeft" value="100">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoPortalSelector" name="selTenpo" class="sel_100per">
			</select>
		</td>
		<%If apstrPortal_BackFlag = "1" Then%>
		<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrPortal_BackArray(2)%>">
		<%End If%>
	</tr>
	<%End If%>
	</table>
</div>
<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintPortal_FcMode%>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Trim(CStr(Session("wk_ComCd")))%>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Trim(CStr(Session("LogonId")))%>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 9%>">
<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMeisai_KitenDay%>">

<%'******* メイン部 *******%>
<table id="idMeisaiMain">
<tr>
	<td id="idMeisaiMain_Left">
		<%'カレンダー%>
		<div id="idCalendarWrapper">
		</div>
		<%'コメント%>
		<div id="idCommentWrapper">
		</div>
	</td>
	<td id="idMeisaiMain_Right">
		<%'日報%>
		<div id="idNippouWrapper">
		</div>
		<%'出勤者一覧%>
		<div id="idWorkerListWrapper">
		</div>
	</td>
</tr>
</table>


<%'******* hidden項目 *******%>
<input type="hidden" id="idHidKitenDay"        name="hidKitenDay"        value="<%= apstrMeisai_KitenDay%>">
<input type="hidden" id="idHidDefaultYear"     name="hidDefaultYear"     value="<%= apstrMeisai_DefYear%>">
<input type="hidden" id="idHidDefaultMonth"    name="hidDefaultMonth"    value="<%= apstrMeisai_DefMonth%>">
<input type="hidden" id="idHidDefaultDay"      name="hidDefaultDay"      value="<%= apstrMeisai_DefDay%>">
<input type="hidden" id="idHidNendoStartMonth" name="hidNendoStartMonth" value="<%= apstrMeisai_NendoStartMonth%>">
<input type="hidden" id="idHidKessanDay"       name="hidKessanDay"       value="<%= apintMeisai_KessanDay%>">
<input type="hidden" id="idHidGatsudoFlag"     name="hidGatsudoFlag"     value="<%= apstrMeisai_GatsudoFlag%>">
<input type="hidden" id="idHidShiftMonth"      name="hidShiftMonth"      value="0">
<input type="hidden" id="idHidShiftDay"        name="hidShiftDay"        value="0">
<input type="hidden" id="idHidJikanHyojiHouhou" name="hidJikanHyojiHouhou" value="<%= apintMeisai_JikanHyojiHouhou%>">

<div id="idCommentRegistDummy">
</div>

<%'******* 画面遷移フォーム *******%>
<form action="" method="post" name="frmJump" onsubmit="return false">
	<input type="hidden" name="hidStartMode"	value="1">
	<input type="hidden" name="hidPageMove"		value="1">
	<input type="hidden" name="hidFromY"		value="">
	<input type="hidden" name="hidFromM"		value="">
	<input type="hidden" name="hidFromD"		value="">
	<input type="hidden" name="hidKigyoCd"		value="<% = Trim(CStr(Session("wk_ComCd"))) %>">
	<input type="hidden" name="hidTenpo"		value="">
	<input type="hidden" name="hidSelTenpo"		value="">
	<input type="hidden" name="hidDispKbn"		value="1">
	<input type="hidden" name="hidBackUrl"		value="<% = Request.ServerVariables("PATH_INFO") %>">
	<input type="hidden" name="hidBackInfo"		value="">

  <%
    'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
  %>
</form>

<%
End Sub
%>

<%
Sub asCreateMeisaiPopUpHtml_Frame()
%>
<%'【POPUP】コメント入力%>
<div id="idCommentInputWrapper" class="PopupWrapper">
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">コメント入力</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER%>" class="img_button PopupCloser" alt="閉じる" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	<%'メイン部%>
	<div id="idCommentInputBody">
		
	</div>
</div>
<%
End Sub
%>


<%
Sub asMeisaiHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asMeisaiHtml_ForSmartPhone() 
'*  機能概要	: 明細画面のHTMLを生成する(スマートフォン向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'*              : Rev 15.8.10  No15-035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>

<%'******* 企業・店舗セレクト *******%>
<div id="idKigyoTenpoSelectWrapper">
	<table style="width:100%">
	<%'企業セレクト%>
	<%If apintPortal_FcMode = 1 Or apintPortal_FcMode = 2 Then%>
		<tr>
			<td class="cell_header cell_center">
				<%If apintPortal_FcMode = 1 Then%>
				企業名(R)
				<%Else%>
				企業名(E)
				<%End If%>
			</td>
		</tr>
		<tr>
			<td class="cell_field">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
				</select>
			</td>
		</tr>
		<%If apstrPortal_BackFlag = "1" Then%>
		<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apstrPortal_BackArray(1)%>">
		<%End If%>
	<%End If%>
	<%'店舗セレクト%>
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	<input type="hidden" id="idTenpoPortalSelector" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>">
	<%Else%>
	<tr>
		<td class="TenpoPortalSearchAreaOpener cell_header_search cell_select_header cell_center">
			出力店舗<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" id="idSearch_TenpoPortal_LayerTop"  name="Search_TenpoPortal_LayerTop"  value="30">
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<select id="idTenpoPortalSelector" name="selTenpo" class="sel_100per">
			</select>
			<%If apstrPortal_BackFlag = "1" Then%>
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrPortal_BackArray(2) %>">
			<%End If%>
		</td>
	</tr>
	<%End If%>
	</table>
	<%'共通セレクトボックス用hidden%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintPortal_FcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Trim(CStr(Session("wk_ComCd")))%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Trim(CStr(Session("LogonId")))%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 9%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMeisai_KitenDay%>">
</div>

<%'******* カレンダー部 *******%>
<div id="idCalendarWrapper" style="margin-bottom:-40px;">
</div>

<%'******* hidden項目 *******%>
<input type="hidden" id="idHidKitenDay"        name="hidKitenDay"        value="<%= apstrMeisai_KitenDay%>">
<input type="hidden" id="idHidDefaultYear"     name="hidDefaultYear"     value="<%= apstrMeisai_DefYear%>">
<input type="hidden" id="idHidDefaultMonth"    name="hidDefaultMonth"    value="<%= apstrMeisai_DefMonth%>">
<input type="hidden" id="idHidDefaultDay"      name="hidDefaultDay"      value="<%= apstrMeisai_DefDay%>">
<input type="hidden" id="idHidNendoStartMonth" name="hidNendoStartMonth" value="<%= apstrMeisai_NendoStartMonth%>">
<input type="hidden" id="idHidKessanDay"       name="hidKessanDay"       value="<%= apintMeisai_KessanDay%>">
<input type="hidden" id="idHidGatsudoFlag"     name="hidGatsudoFlag"     value="<%= apstrMeisai_GatsudoFlag%>">
<input type="hidden" id="idHidShiftMonth"      name="hidShiftMonth"      value="0">
<input type="hidden" id="idHidShiftDay"        name="hidShiftDay"        value="0">
<input type="hidden" id="idHidJikanHyojiHouhou" name="hidJikanHyojiHouhou" value="<%= apintMeisai_JikanHyojiHouhou%>">
<div id="idCommentRegistDummy">
</div>

<%'******* コメント入力部 *******%>
<div id="idCommentInputWrapper" class="PopupWrapper">
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">コメント入力</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER%>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	<%'メイン部%>
	<div id="idCommentInputBody">
		
	</div>
</div>

<%'******* 画面遷移フォーム *******%>
<form action="" method="post" name="frmJump" onsubmit="return false">
  <input type="hidden" name="hidStartMode"	value="1">
  <input type="hidden" name="hidPageMove"	value="1">
  <input type="hidden" name="hidFromY"		value="">
  <input type="hidden" name="hidFromM"		value="">
  <input type="hidden" name="hidFromD"		value="">
  <input type="hidden" name="hidKigyoCd"	value="<% = Trim(CStr(Session("wk_ComCd"))) %>">
  <input type="hidden" name="hidTenpo"		value="">
  <input type="hidden" name="hidSelTenpo"	value="">
  <input type="hidden" name="hidDispKbn"	value="1">
  <input type="hidden" name="hidBackUrl"    value="<% = Request.ServerVariables("PATH_INFO") %>">
  <input type="hidden" name="hidBackInfo"   value="">

  <%
    'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
  %>
</form>

<%
End Sub
%>
