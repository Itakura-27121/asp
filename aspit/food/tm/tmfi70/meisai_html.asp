<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xIdx
	Dim xTenpoCd
	Dim apstrSelTenpo

'--------------------------------------------------
' 店舗検索レイヤー部分(個別処理)
'--------------------------------------------------
Call asCreateTenpoSearchHtml()
Call asIncludeTenpoSearchHeader

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:900px">
<form id="idFrmSearch" name="frmSearch" method="post" action="default.asp">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="10%">
		<col width="40%">
		<col width="10%">
		<col width="*">
	</colgroup>
	<tr>
		<td class="common_search_cell_header" colspan="4" align="center">
			設定絞込条件
		</td>
	</tr>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpenerSearch" rowspan="3">
			店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
				 class="img_button" width="20px" height="20px">
		</td>
		<td class="cell_field" rowspan="3">
			<%If apintMeisai_TenpoListCnt > 0 Then%>
			<select style="width: 99%" size="15" multiple id="idSelTenpo" name="selTenpo">
				<option id="idTenpoSelectoeOption_<%=P_CON_NO_SELECT%>" value="<%= P_CON_NO_SELECT%>" SELECTED>選択無し</option>
			<% For xIdx = 0 To UBound(aparrMeisai_TenpoList, 2) %>
				<option id="idTenpoSelectoeOption_<%=aparrMeisai_TenpoList(0, xIdx)%>" value="<%= aparrMeisai_TenpoList(0, xIdx)%>"><%= aparrMeisai_TenpoList(1, xIdx)%></option>
			<% Next %>
			</select>
			<%End If%>
		</td>
		<td class="common_search_cell_header">
			部門
		</td>
		<td class="cell_field">
			<%If apintMeisai_BumonListCnt > 0 Then%>
			<select style="width: 99%" size="5" multiple id="idSelBumon" name="selBumon">
				<%Call csMakeTblList3(aparrMeisai_BumonList, apintMeisai_BumonListCnt, 0, 1, P_CON_NO_SELECT, P_CON_NO_SELECT, "選択無し")%>
			</select>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			大分類
		</td>
		<td class="cell_field">
			<%If apintMeisai_DaibunruiListCnt > 0 Then%>
			<select style="width: 99%" size="5" multiple id="idSelDaibunrui" name="selDaibunrui">
				<%Call csMakeTblList3(aparrMeisai_DaibunruiList, apintMeisai_DaibunruiListCnt, 0, 1, P_CON_NO_SELECT, P_CON_NO_SELECT, "選択無し")%>
			</select>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			中分類
		</td>
		<td class="cell_field">
			<%If apintMeisai_ChubunruiListCnt > 0 Then%>
			<select style="width: 99%" size="5" multiple id="idSelChubunrui" name="selChubunrui">
				<%Call csMakeTblList3(aparrMeisai_ChubunruiList, apintMeisai_ChubunruiListCnt, 0, 1, P_CON_NO_SELECT, P_CON_NO_SELECT, "選択無し")%>
			</select>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			変更前科目
		</td>
		<td class="cell_field">
			<%If apintMeisai_KamokuListCnt > 0 Then%>
			<select style="width: 99%" size="5" multiple id="idSelKamoku1" name="selKamoku1">
				<%Call csMakeTblList3(aparrMeisai_KamokuList, apintMeisai_KamokuListCnt, 0, 1, P_CON_NO_SELECT, P_CON_NO_SELECT, "選択無し")%>
			</select>
			<%End If%>
		</td>
		<td class="common_search_cell_header">
			変更後科目
		</td>
		<td class="cell_field">
			<%If apintMeisai_KamokuListCnt > 0 Then%>
			<select style="width: 99%" size="5" multiple id="idSelKamoku2" name="selKamoku2">
				<%Call csMakeTblList3(aparrMeisai_KamokuList, apintMeisai_KamokuListCnt, 0, 1, P_CON_NO_SELECT, P_CON_NO_SELECT, "選択無し")%>
			</select>
			<%End If%>
		</td>
	</tr>
	</table>

	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="10%">
		<col width="*">
	</colgroup>
	<tr>
		<td class="common_search_cell_header" colspan="4" align="center">
			表示条件
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_field">
			<select name="selHyojiKensu" id="selHyojiKensu" style="width:8%;" onchange="asjSetHyojiKensu(this.value);">
				<option value="5">5</option>
				<option value="10">10</option>
				<option value="15">15</option>
				<option value="20" selected>20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				<option value="100">100</option>
			</select>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			表示順
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoHyojiJyun" id="rdoHyojiJyun_<%=P_CON_MEISAI_NONE_HENKAN%>" value="<%=P_CON_MEISAI_NONE_HENKAN%>" checked><label for="rdoHyojiJyun_<%=P_CON_MEISAI_NONE_HENKAN%>">部門、店舗、大分類、中分類</label>
			<input type="radio" name="rdoHyojiJyun" id="rdoHyojiJyun_<%=P_CON_MEISAI_ADD_HENKAN%>"    value="<%=P_CON_MEISAI_ADD_HENKAN%>"           ><label for="rdoHyojiJyun_<%=P_CON_MEISAI_ADD_HENKAN%>">変換前科目、部門、店舗、大分類、中分類</label><br>


		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" 
	     class="img_button img_right" style="margin-top: 10px;"
	     alt="入力リセット" onclick="reset();asjCookieLoad();"/>

<input type="hidden" name="hidSelKigyo"   value="<%= aplngLogonKigyoCd%>">
<input type="hidden" name="hidHyojiKensu">

<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= P_CON_FCKBN%>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOKBN%>">
<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">
<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmLayer">
<input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"     value="<%= xTenpoCd %>">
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
<div id="idInsertLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1 divTitleBox1Red">
		<div class="divTitleBox2 divTitleBox1Red">
			<div class="divTitleBox3"><% = P_CON_TITLE_LAYER %></div>
		</div>
	</div>
	<div id="idInsertLayerMeisai">
	</div>
</div>
<%
End Sub
%>

