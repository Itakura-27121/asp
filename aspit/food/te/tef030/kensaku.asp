<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: gef040からの移行(ﾌﾟﾛｸﾞﾗﾑ名のみ変更。仕様書はgef040のまま)
'*  　　　　　　　: ※店舗名は全店舗表示に変更
'*  　　　　　　　: 　閉店店舗対応済
'*  　　　　　　　: →Rev 12.8.3 より新系プログラムに変更
'*  更新履歴　　　: Rev 11.9.26 新規作成 by 神田
'*  　　　　　　　: Rev 12.8.3  新勤怠4次対応 by 神田
'************************************************************************
%>

<%
Function afMain_Kensaku()
'************************************************************************
'*  関数名　　　: Function afMain_Kensaku()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************

	afMain_Kensaku = False


	'基点日はシステム日付
	apstrKitenbi = Left(cfSetDatetime(), 10)

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If

	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If


	afMain_Kensaku = True

End Function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Kensaku()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false;">

<table width="100%">

<tr><td>

<%If Cstr(Session("wk_ComType")) = CON_HONBU Then%>
<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<tr>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" width="100px" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
		</td>
	</tr>
</table>
<%End If%>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" alt="入力リセット" onclick="document.frmKensaku.reset();">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<%'ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="50">
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">

	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">

	<%'検索部保持項目%>
	<input type="hidden" id="idhidSelTenpo" value="<%=cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
	<%'明細部保持項目%>
	<input type="hidden" id="idhidTenpoCode">
	<input type="hidden" id="idhidDateFrom">
	<input type="hidden" id="idhidDateTo">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<%
End Sub
%>
