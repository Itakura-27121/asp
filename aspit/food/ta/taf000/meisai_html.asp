<!-- Rev 11.5.6 meisai_html.asp -->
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
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*          	: Rev 13.1.16 直営/FC別の表示機能追加 by 井上
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'*  　　　　	: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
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
		<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apstrPortal_DDown("KigyoCd")%>">
		<%End If%>
	</tr>
	<%End If%>
	<%'店舗セレクト%>
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	<input type="hidden" id="idTenpoPortalSelector" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>">
	<%Else%>
	<tr>
		<td class="cell_header_search cell_select_header TenpoPortalSearchAreaOpener">
			出力店舗<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align: middle;width:40px;height:20px;">
			<input type="hidden" id="idSearch_TenpoPortal_LayerTop"  name="Search_TenpoPortal_LayerTop"  value="100">
			<input type="hidden" id="idSearch_TenpoPortal_LayerLeft" name="Search_TenpoPortal_LayerLeft" value="100">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoPortalSelector" name="selTenpo" class="sel_100per">
			</select>
		</td>
		<%If apstrPortal_BackFlag = "1" Then%>
		<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrPortal_DDown("TenpoCd")%>">
		<input type="hidden" id="idSelect_Tenpo_InitTenpoList" name="Select_Tenpo_InitTenpoList" value="<%= apstrPortal_DDown("TenpoList")%>">
		<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) <> "4") Then%>
		<input type="hidden" id="idSelect_Tenpo_InitKbn"   name="Select_Tenpo_InitKbn"   value="<%= apstrPortal_DDown("TenpoSelectKbn")%>">
		<input type="hidden" id="idSelect_Tenpo_FcKigyo"   name="Select_Tenpo_FcKigyo"   value="<%= apstrPortal_DDown("TenpoFcKigyokei")%>">
		<%End If%>
		<%Else%>
		<input type="hidden" id="idSelect_Tenpo_InitTenpoList" name="Select_Tenpo_InitTenpoList" value="">
		<%End If%>
	</tr>
	<%End If%>
	</table>
</div>
<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintPortal_FcMode%>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Trim(CStr(Session("wk_ComCd")))%>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Trim(CStr(Session("LogonId")))%>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 0%>">
<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMeisai_KitenDay%>">
<input type="hidden" id="idSelect_Common_PortalId"     name="Select_Common_PortalId"     value="<%= SYS_PORTAL_ID_URIAGE%>">
<input type="hidden" id="idSelect_Commom_HyojiFlg"     name="Select_Commom_HyojiFlg"     value="0">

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
		<%'グラフ%>
		<div id="idGraphWrapper">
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

<input type="hidden" id="idHidDefDispDateSetting"     name="hidDefDispDateSetting"     value="<%= apintMeisai_DefDispDateSetting%>">

<div id="idCommentRegistDummy">
</div>

<%'******* 画面遷移フォーム *******%>
<form name="frmJump" target="_self" action="">
	<%Call csMoveDisp_hiddenHtml(0, 0, 0, "../" & SESSION("PROCID") & "/portal.asp", "../" & SESSION("PROCID") & "/portal.asp", 1)%>
	<input type="hidden" name="hidStartMode" value="1">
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
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*          	: Rev 13.1.16 直営/FC別の表示機能追加 by 井上
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'*  　　　　	: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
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
		<%If apstrPortal_BackFlag = "1" Then%>
		<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apstrPortal_DDown("KigyoCd")%>">
		<%End If%>
	</tr>
	<%End If%>
	<%'店舗セレクト%>
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	<input type="hidden" id="idTenpoPortalSelector" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>">
	<%Else%>
	<tr>
		<td class="TenpoPortalSearchAreaOpener cell_header_search cell_select_header cell_center">
			出力店舗<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align: middle;width:40px;height:20px;">
			<input type="hidden" id="idSearch_TenpoPortal_LayerTop"  name="Search_TenpoPortal_LayerTop"  value="30">
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<select id="idTenpoPortalSelector" name="selTenpo" class="sel_100per">
			</select>
			<%If apstrPortal_BackFlag = "1" Then%>
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrPortal_DDown("TenpoCd")%>">
			<input type="hidden" id="idSelect_Tenpo_InitTenpoList" name="Select_Tenpo_InitTenpoList" value="<%= apstrPortal_DDown("TenpoList")%>">
			<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) <> "4") Then%>
			<input type="hidden" id="idSelect_Tenpo_InitKbn"   name="Select_Tenpo_InitKbn"   value="<%= apstrPortal_DDown("TenpoSelectKbn")%>">
			<input type="hidden" id="idSelect_Tenpo_FcKigyo"   name="Select_Tenpo_FcKigyo"   value="<%= apstrPortal_DDown("TenpoFcKigyokei")%>">
			<%End If%>
			<%Else%>
			<input type="hidden" id="idSelect_Tenpo_InitTenpoList" name="Select_Tenpo_InitTenpoList" value="">
			<%End If%>
		</td>
	</tr>
	<%End If%>
	</table>
	<%'共通セレクトボックス用hidden%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintPortal_FcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Trim(CStr(Session("wk_ComCd")))%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Trim(CStr(Session("LogonId")))%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 0%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMeisai_KitenDay%>">
	<input type="hidden" id="idSelect_Common_PortalId"     name="Select_Common_PortalId"     value="<%= SYS_PORTAL_ID_URIAGE%>">
	<input type="hidden" id="idSelect_Commom_HyojiFlg"     name="Select_Commom_HyojiFlg"     value="0">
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
<input type="hidden" id="idHidClickComment"    name="hidClickComment"    value="99">

<input type="hidden" id="idHidDefDispDateSetting"     name="hidDefDispDateSetting"     value="<%= apintMeisai_DefDispDateSetting%>">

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
<form name="frmJump" target="_self" action="">
	<%Call csMoveDisp_hiddenHtml(0, 0, 0, "../" & SESSION("PROCID") & "/portal.asp", "../" & SESSION("PROCID") & "/portal.asp", 1)%>
	<input type="hidden" name="hidStartMode" value="1">
</form>

<%
End Sub
%>
