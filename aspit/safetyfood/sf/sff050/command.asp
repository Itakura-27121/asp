<!-- Rev 17.10.5 command.asp -->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 12.11.13 見積作成支援対応 by 田坂
'*              : Rev 13.8.8   国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*              : Rev 17.10.5  No.17_050 コマンドボタン画像置き換え by 鈴木
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次(hidCommandInitFlagを追加) by 矢俣
'************************************************************************
Response.Charset = "Shift_JIS"
%>
<div class="divImageBox">
	<%'【左側】%>
	<img border="0" class="img_left img_button CommandButton" name="imgCmdSearch"          alt="検索実行"             src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdShohin"          alt="商品"                 src="<%= P_CON_IMG_CMD_SHOHIN%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdMaker"           alt="メーカー"             src="<%= P_CON_IMG_CMD_MAKER%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdMakerKokubu"     alt="メーカー(国分)"       src="<%= P_CON_IMG_CMD_MAKER_KOKUBU%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdCategory"        alt="カテゴリ"             src="<%= P_CON_IMG_CMD_CATEGORY%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdReSearch"        alt="再検索"               src="<%= P_CON_IMG_CMD_RESEARCH%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdMoreSearch"      alt="さらに絞込み"         src="<%= P_CON_IMG_CMD_MORESEARCH%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdShosai"          alt="詳細表示"             src="<%= P_CON_IMG_CMD_SHOSAI%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdDownload"        alt="ダウンロード"         src="<%= G_CON_IMG_CMD_DOWNLOAD%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdHanbaiJisseki"   alt="販売実績"             src="<%= P_CON_IMG_CMD_HAN_JISSEKI%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdMitumoriSakusei" alt="見積入力"             src="<%= G_CON_IMG_CMD_ESTIMATE_INPUT_FOR_FS%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton("商品データ照会", Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_ANSHIN)
	%>
</div>
<%'****** 画面再読込み用フォーム ******%>
<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
<form name="frmReload" action="../sff059/default.asp" method="POST" target="_self" onsubmit="return false">
<%Else%>
<form name="frmReload" action="../sff050/default.asp" method="POST" target="_self" onsubmit="return false">
<%End If%>
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode"        name="hidShoriMode"        value="">
	<input type="hidden" id="hidWorkDateTime"     name="hidWorkDateTime"     value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidMoreSearchFlag"   name="hidMoreSearchFlag"   value="">
	<input type="hidden" id="hidCurrentPage"      name="hidCurrentPage"      value="1">
	<%'検索条件(上部)%>
	<input type="hidden" id="hidMeisaiKubun"      name="hidMeisaiKubun"      value="<%= Trim(CStr(Request("hidMeisaiKubun")))%>">
	<input type="hidden" id="hidWithImage"        name="hidWithImage"        value="<%= Trim(CStr(Request("hidWithImage")))%>">
	<input type="hidden" id="hidDispCnt"          name="hidDispCnt"          value="<%= Trim(CStr(Request("hidDispCnt")))%>">
	<input type="hidden" id="hidOrderTarget"      name="hidOrderTarget"      value="<%= Trim(CStr(Request("hidOrderTarget")))%>">
	<input type="hidden" id="hidOrderKubun"       name="hidOrderKubun"       value="<%= Trim(CStr(Request("hidOrderKubun")))%>">
	<input type="hidden" id="hidSearchTarget"     name="hidSearchTarget"     value="<%= Trim(CStr(Request("hidSearchTarget")))%>">
	<%'その他%>
	<input type="hidden" id="hidWorkInitFlag"     name="hidWorkInitFlag"     value="1">
	<input type="hidden" id="hidMeisaiCount"      name="hidMeisaiCount"      value="<%= Trim(CStr(Request("hidMeisaiCount")))%>">
	<input type="hidden" id="hidDowanloadKubun"   name="hidDowanloadKubun"   value="0">
	<input type="hidden" id="hidJyokenReturnFlag" name="hidJyokenReturnFlag" value="0">
	<input type="hidden" id="hidCommandInitFlag"  name="hidCommandInitFlag"  value="0">
	<%'引き回し必要%>
	<input type="hidden" id="flgYosanSelect"      name="flgYosanSelect"      value="<%= Trim(CStr(Request("flgYosanSelect")))%>">
	<%
	'jyoken/include.aspの検索条件の入力値セット用hidden生成関数を呼び出し
	Call asCreateHtml_Hidden_AllJyoken()
	%>
</form>

<!--商品詳細ポップアップ表示用-->
<form name="frmShohinInfo" action="../sff010/default.asp" method="POST" target="_blank">
	<input type="hidden" id="hidStartMode_sff010"              name="hidStartMode"              value="2">
	<input type="hidden" id="hidSessionID_sff010"              name="hidSessionID"              value="<%= Session.SessionID%>">
	<input type="hidden" id="hidWorkDateTime_sff010"           name="hidWorkDateTime"           value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidJICode_sff010"                 name="hidJICode"                 value="">
	<input type="hidden" id="hidKaikeiUnit_sff010"             name="hidKaikeiUnit"             value="<%= Trim(CStr(Request("hidKaikeiTanni")))%>">
	<input type="hidden" id="hidBaseDate_sff010"               name="hidBaseDate"               value="<%= Trim(CStr(Request("hidKijyunDate")))%>">
	<input type="hidden" id="hidProgramGroupOutFlg_sff010"     name="hidProgramGroupOutFlg"     value="<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>0<%Else%>1<%End If%>">
</form>

<!--見積入力ポップアップ表示用-->
<form name="frmMitumoriNyuuryoku" action="../sff220/default.asp" method="POST" target="_blank">
	<input type="hidden" id="hidStartMode_sff220"    name="hidStartMode"    value="2">
	<input type="hidden" id="hidTransitFlag_sff220"  name="hidTransitFlag"  value="2">
	<input type="hidden" id="hidWkCreateDate_sff220" name="hidWkCreateDate" value="<%= Request("hidWorkDateTime")%>">
</form>
