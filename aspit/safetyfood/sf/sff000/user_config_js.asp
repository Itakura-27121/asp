<!-- user_config_js -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: user_config_js.asp
'*	機能概要		: ユーザ設定画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************

Sub asMake_UserConfigJavaScript()
'************************************************************************
'*	関数名			: Sub asMake_UserConfigJavaScript
'*	機能概要		: ユーザ設定画面のJavaScript作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************

'************************************************************************
'*	Javascript関数名: -
'*	機能概要		: 初期ロード処理・コマンドボタン定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgConfig").toggle(<% = cfBoolToJs(apblnImgConfigVisible) %>);
	$("#imgUserConfig").toggle(<% = cfBoolToJs(apblnImgUserConfigVisible) %>);
	$("#imgDelete").toggle(<% = cfBoolToJs(apblnImgDeleteVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(apblnImgUpdateVisible) %>);
});
$(function() {
	// ○コマンド左側
	// 環境設定ボタン押下時処理
	$("#imgConfig").click(function(){
		asjConfig();
	});
	// ユーザ設定ボタン押下時処理
	$("#imgUserConfig").click(function(){
		asjUserConfig();
	});
	
	// ○コマンド右側
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
	
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete();
	});
})
<%
'------ ○コマンド左側

'************************************************************************
'*	Javascript関数名: asjConfig
'*	機能概要		: 環境設定画面に移動
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjConfig() {
	frmMove.hidMode.value = <% = P_CON_MODE_CONFIG %>;
	frmMove.hidPhase.value = <% = P_CON_PHASE_INIT %>;
	frmMove.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjUserConfig
'*	機能概要		: ユーザ設定画面に移動
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjUserConfig() {
	frmMove.hidMode.value = <% = P_CON_MODE_USER_CONFIG %>;
	frmMove.hidPhase.value = <% = P_CON_PHASE_INIT %>;
	frmMove.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
var apAddCount = 0;
function asjUpdate() {
	if (!asjCheckUpdate()) {
		return false;
	}
	
	frmMain.hidPhase.value = <% = P_CON_PHASE_UPDATE %>;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckUpdate
'*	機能概要		: 更新チェック
'*	引数			: なし
'*	戻り値			: チェック成否
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjCheckUpdate() {
	var xPostUserObj;
	var xConvertUserObj;
	var xIdx;
	
	for (xIdx = 0; xIdx < frmMain.hidSelectCount.value; xIdx++) {
		xConvertUserObj = document.getElementById("selConvertUserId"+xIdx);
		if (xConvertUserObj.selectedIndex == 0) {
			<%'	変換ユーザID・必須チェックエラー %>
			alert(cfReplaceMessage(MSG_ERR001, "変換ユーザID"));
			xConvertUserObj.focus();
			return false;
		}
	}
	for (xIdx = 0; xIdx < apAddCount; xIdx++) {
		xPostUserObj = document.getElementById("txtAddPostUser"+xIdx);
		xConvertUserObj = document.getElementById("selAddConvertUserId"+xIdx);
		if (!xPostUserObj.disabled) {
			if (!csFuncChkSQL(xPostUserObj)) {
				return false;
			}
			if (xConvertUserObj.selectedIndex > 0) {
				<%'	POSTUser・必須チェック %>
				if (!csFuncIsBlank(xPostUserObj, "POSTUser")) {
					return false;
				}
				<%'	POSTUser・桁チェック %>
				if (!csFuncChkLength(xPostUserObj, 20)) {
					return false;
				}
			} else {
				if (xPostUserObj.value.length > 0) {
					<%'	変換ユーザID・必須チェックエラー %>
					alert(cfReplaceMessage(MSG_ERR001, "変換ユーザID"));
					xConvertUserObj.focus();
					return false;
				}
			}
		}
	}
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjDelete
'*	機能概要		: 削除処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjDelete() {
	var xIdx;
	var xNoCheck = true;
	var xDelChecks = document.getElementsByName("chkDelete");
	
	for (xIdx = 0; xIdx < xDelChecks.length; xIdx++) {
		if (xDelChecks[xIdx].checked) {
			xNoCheck = false;
		}
	}
	if (xNoCheck) {
		<%'削除する場合、チェックボックスに１つ以上チェックしてください%>
		alert(MSG_ERR008);
		return false;
	}
	
	frmMain.hidPhase.value = <% = P_CON_PHASE_DELETE %>;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjUserAdd
'*	機能概要		: ユーザ追加処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjUserAdd() {
	var xClone = $("#tbodyUserAddBase > *").clone();
	xClone.find(".txtAddPostUser").removeAttr("disabled");
	xClone.find(".txtAddPostUser").attr("id","txtAddPostUser"+apAddCount);
	xClone.find(".txtAddPostUser").attr("name","txtAddPostUser"+apAddCount);
	xClone.find(".txtAddPostUser").val("");
	xClone.find(".selAddConvertUserId").removeAttr("disabled");
	xClone.find(".selAddConvertUserId").attr("id","selAddConvertUserId"+apAddCount);
	xClone.find(".selAddConvertUserId").attr("name","selAddConvertUserId"+apAddCount);
	$("#tbodyUserConfig").append(xClone);
	apAddCount++;
	
	frmMain.hidAddCount.value = apAddCount;
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveFirstPage
'*	機能概要		: ページ遷移：最初のページ
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjMoveFirstPage() {
	asjMovePage(1);
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveLastPage
'*	機能概要		: ページ遷移：最後のページ
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjMoveLastPage() {
	asjMovePage(frmMain.hidPageMax.value);
}
<%
'************************************************************************
'*	Javascript関数名: asjMovePrevPage
'*	機能概要		: ページ遷移：前のデータ
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjMovePrevPage() {
	if (!asjConfirmMovePage()) {
		return false;
	}
	frmMain.hidPhase.value = <% = P_CON_PHASE_PREV %>;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveNextPage
'*	機能概要		: ページ遷移：次のデータ
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjMoveNextPage() {
	if (!asjConfirmMovePage()) {
		return false;
	}
	frmMain.hidPhase.value = <% = P_CON_PHASE_NEXT %>;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjMovePage
'*	機能概要		: ページ遷移：指定ページ
'*	引数			: xPage:ページ番号
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjMovePage(xPage) {
	if (!asjConfirmMovePage()) {
		return false;
	}
	frmMain.hidPhase.value = <% = P_CON_PHASE_NEXT %>;
	frmMain.hidRcdNumber.value = <% = P_CON_PAGE_MAX %> * (xPage - 2);
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjConfirmMovePage
'*	機能概要		: ページ遷移時の更新確認
'*	引数			: xPage:ページ番号
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjConfirmMovePage() {
var apNoChange = true;
	var xIdx;
	var xDelChecks = document.getElementsByName("chkDelete");
	var xConvertUserObj;
	
	<%'削除チェックの操作有無チェック %>
	for (xIdx = 0; xIdx < xDelChecks.length; xIdx++) {
		if (xDelChecks[xIdx].checked) {
			apNoChange = false;
			break;
		}
	}
	<%'変換ユーザID（既存分）の変更チェック %>
	if (apNoChange) {
		for (xIdx = 0; xIdx < frmMain.hidSelectCount.value; xIdx++) {
			xConvertUserObj = document.getElementById("selConvertUserId"+xIdx);
			if (!xConvertUserObj.options[xConvertUserObj.selectedIndex].defaultSelected) {
				apNoChange = false;
				break;
			}
		}
	}
	<%'POSTUser・変換ユーザID（追加分）の変更チェック %>
	if (apNoChange) {
		for (xIdx = 0; xIdx < apAddCount; xIdx++) {
			if (document.getElementById("txtAddPostUser"+xIdx).value.length > 0) {
				apNoChange = false;
				break;
			}
			if (document.getElementById("selAddConvertUserId"+xIdx).selectedIndex > 0) {
				apNoChange = false;
				break;
			}
		}
	}
	if (apNoChange) {
		<%'何も変更が無ければそのまま画面遷移 %>
		return true;
	}
	<%'更新対象がありますが、更新後改ページしますか？キャンセル押下時は変更内容は無視されます %>
	if (confirm(MSG_COMF009)) {
		if (asjCheckUpdate()) {
			frmMain.hidUpdateFlg.value = true;
		} else {
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjOnChangeConvertUserId
'*	機能概要		: 変換ユーザID変更時の処理
'*	引数			: xSelect:変換ユーザIDのSELECT
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjOnChangeConvertUserId(xSelect) {
	//if (xSelect.selectedIndex > 0) {
	//	apNoChange = false;
	//}
}
<%
	' 必須チェック用
	Call csFuncIsBlank()
	' SQL文チェック
	Call csFuncChkSQL()
	' 桁チェック用
	Call csFuncChkLength()
End Sub
%>
