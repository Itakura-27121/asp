<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*                : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*  　　　　　    : Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************

%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" class="img_left img_button" alt="プレビュー" onclick="asjPrepareExecute(2);">


<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_SHIFT)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">

</div>
	
    <%'戻る対応◆%>
	<form action="" method="post" id="frmPageMove" name="frmPageMove" onsubmit="return false">
		<input type="hidden" id="hidTER10"          name="hidTER10"         value="">   <%'2:日別、3：従業員別%>
		<input type="hidden" id="hidYjtLogonKigyo"  name="hidYjtLogonKigyo" value="">	<%'ﾛｸﾞｵﾝ企業CD%>
		<input type="hidden" id="hidYjtFcKigyo"     name="hidYjtFcKigyo"    value="">	<%'FC企業CD %>
		<input type="hidden" id="hidYjtGatudo"      name="hidYjtGatudo"     value="">	<%'検索月度 %>
		<input type="hidden" id="hidYjtDateFrom"    name="hidYjtDateFrom"   value="">	<%'検索年月日(From) %>
		<input type="hidden" id="hidYjtDateTo"      name="hidYjtDateTo"     value="">	<%'検索年月日(To) %>
		<input type="hidden" id="hidYjtTenpoList"   name="hidYjtTenpoList" 	value="">	<%'検索店舗リスト %>
		<input type="hidden" id="hidYjtBusyo"       name="hidYjtBusyo"      value="">	<%'検索部署CD %>
		<input type="hidden" id="hidYjtEmployee"    name="hidYjtEmployee"   value="">	<%'検索従業員区分 %>
		<input type="hidden" id="hidYjtJyugyoinCd"  name="hidYjtJyugyoinCd" value="">	<%'検索従業員CD%>
		<input type="hidden" id="hidYjtOuenDisp"    name="hidYjtOuenDisp"   value="">	<%'検索応援元表示区分 %>
		<input type="hidden" id="hidYjtBudRet"      name="hidYjtBudRet"     value="">	<%'検索予実検索 %>
		<input type="hidden" id="hidYjtSyainCd"     name="hidYjtSyainCd"    value="">	<%'選択従業員CD %>
		<input type="hidden" id="hidYjtTenpo"       name="hidYjtTenpo"      value="">	<%'選択店舗CD%>
		<input type="hidden" id="hidYjtSelectDate"  name="hidYjtSelectDate" value="">	<%'選択日付 %>
		
		<input type="hidden" id="hidYjShihutoLink"  name="hidYjShihutoLink" value="0">	<%'(週間)シフト入力ボタン表示制御%>
		<input type="hidden" id="hidLinkDateFrom"   name="hidLinkDateFrom" value="">	<%'リンク年月日(From) %>
		<input type="hidden" id="hidLinkDateTo"     name="hidLinkDateTo"   value="">	<%'リンク年月日(To) %>
		<input type="hidden" id="hidLinktGatudo"    name="hidLinktGatudo"   value="">	<%'リンク月度情報 %>
		<%  'セッションチェック用hidden
	    Call csSessionCheck_hiddenHtml()%>
	</form>

	<form action="" method="post" id="frmPageMove_TEF060" name="frmPageMove_TEF060" onsubmit="return false">
		<input type="hidden" name="hidPageMove"         value="1">  <%'画面遷移モード%>
		<input type="hidden" name="intExecKubun"        value="1">	<%'処理区分%>
		<input type="hidden" name="radKensakuJyouken"   value="">	<%'表示条件 %>
		<input type="hidden" name="hidselDate"          value="">	<%'年月日or対象期間（From） %>
		<input type="hidden" name="intTargetDays"       value="">	<%'対象期間（日数） %>
		<input type="hidden" name="selKigyo"            value="">	<%'企業CD %>
		<input type="hidden" name="selTenpo" 	        value="">	<%'店舗CD %>
		<input type="hidden" name="selBusyo"            value="">	<%'部署CD %>
		<input type="hidden" name="intJugyoinKubun"     value="">	<%'従業員区分 %>
		<input type="hidden" name="txtSyainCd"          value="">	<%'従業員CD%>
		<input type="hidden" name="intAgeKubun"         value="3">	<%'年齢 %>
        <input type="hidden" name="hidBackUrl"          value="<% cwStr(Request.ServerVariables("PATH_INFO")) %>">
        <input type="hidden" name="hidBackInfo"         value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">    
		<%  'セッションチェック用hidden
	    Call csSessionCheck_hiddenHtml()%>
	</form>
	<form action="" method="post" id="frmPageMove_TEF210" name="frmPageMove_TEF210" onsubmit="return false">
		<input type="hidden" name="hidPageMove"         value="1">  <%'画面遷移モード%>
		<input type="hidden" name="intExecKubun"        value="1">	<%'処理区分%>
		<input type="hidden" name="intTargetKikanKubun" value="">	<%'対象期間区分 %>
		<input type="hidden" name="dateTargetGatsudo"   value="">	<%'対象期間(月度) %>
		<input type="hidden" name="dateTargetDate"      value="">	<%'対象期間(年月日) %>
		<input type="hidden" name="intTargetDays"       value="">	<%'対象期間(日数) %>
		<input type="hidden" name="lngKigyo"            value="">	<%'企業CD %>
		<input type="hidden" name="intTenpo" 	        value="">	<%'店舗CD %>
		<input type="hidden" name="intBusho"            value="">	<%'部署CD %>
		<input type="hidden" name="intJugyoinKubun"     value="">	<%'従業員区分 %>
		<input type="hidden" name="strJugyoinCd"        value="">	<%'従業員CD%>
		<input type="hidden" name="intAgeKubun"         value="9">	<%'年齢 %>
		<input type="hidden" name="intKanrikubun1"      value="0">	<%'管理区分1 %>
		<input type="hidden" name="intKanrikubun2"      value="0">	<%'管理区分2 %>
		<input type="hidden" name="intKanrikubun3"      value="0">	<%'管理区分3 %>
        <input type="hidden" name="hidBackUrl"          value="<% cwStr(Request.ServerVariables("PATH_INFO")) %>">
        <input type="hidden" name="hidBackInfo"         value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">    
		<%  'セッションチェック用hidden
	    Call csSessionCheck_hiddenHtml()%>
	</form>
