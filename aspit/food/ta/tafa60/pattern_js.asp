<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_js.asp
'*	機能概要		: 売上データダウンロード：売上データパターン設定JavaScript
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*	         		: Rev 18.8.1   No.18_034  売上データダウンロード項目追加の件②(s-853) by 松尾み 
'*                  : Rev 20.6.18  No.119 【売上データダウンロード】FL管理用データの計算式に応援時間と人件費追加させる（s-1051）by 力久
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'*                  : Rev 22.12.21 V2A9-405 レスポンス向上対応（s-1180） by 白水
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript
'*	機能概要		: 売上データパターン設定のJavaScript定義
'*	引数			: ByVal vStep：ステップ1～3の区分
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Sub asCreatePatternJavascript(ByVal vStep)
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
<%
	If Not(apblnIsError) Then
		'JavaScript関数定義
		Select Case vStep
		Case 1
			Call asCreatePatternJavascript_Sub_1()
		Case 2
			Call asCreatePatternJavascript_Sub_2()
		Case 3
			Call asCreatePatternJavascript_Sub_3()
		End Select
	End If
%>
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript_Sub_1
'*	機能概要		: 売上データパターン設定(パターン選択画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Sub asCreatePatternJavascript_Sub_1()

'************************************************************************
'*	Javascript関数名: asjToggleTree
'*	機能概要		: ツリーのトグル処理
'*	引数			: vKey：グループ特定用キー
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjToggleTree(vKey) {
	$(".group_"+vKey).toggle();
}
<%
'************************************************************************
'*	Javascript関数名: asjPatternEdit
'*	機能概要		: 編集開始ボタン押下時の処理
'*	引数			: vKigyoCd：企業CD
'*					: vPatternCd：パターンCD
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjPatternEdit(vKigyoCd, vPatternCd) {
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.hidShoriMode.value = 1;
	frmMain.hidKigyoCd.value = vKigyoCd;
	frmMain.hidPatternCd.value = vPatternCd;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjPatternCopy
'*	機能概要		: 複写開始ボタン押下時の処理
'*	引数			: vKigyoCd：企業CD
'*					: vPatternCd：パターンCD
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjPatternCopy(vKigyoCd, vPatternCd) {
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.hidShoriMode.value = 2;
	frmMain.hidKigyoCd.value = vKigyoCd;
	frmMain.hidPatternCd.value = vPatternCd;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjPatternDelete
'*	機能概要		: 削除ボタン押下時の処理
'*	引数			: vKigyoCd：企業CD
'*					: vPatternCd：パターンCD
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjPatternDelete(vKigyoCd, vPatternCd) {
	if (!confirm(MSG_COMF004)) {
		return;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 1;
	frmMain.hidShoriMode.value = 3;
	frmMain.hidKigyoCd.value = vKigyoCd;
	frmMain.hidPatternCd.value = vPatternCd;
	frmMain.submit();
}
<%
End Sub


'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript_Sub_2
'*	機能概要		: 売上データパターン設定(項目選択画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Sub asCreatePatternJavascript_Sub_2()

'************************************************************************
'*	Javascript関数名: asjChoiceColumn
'*	機能概要		: 追加ボタン押下時の処理
'*	引数			: vIdx：選択元項目INDEX
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjChoiceColumn(vIdx) {
	var xColFixType		 = $("#hidColFixType_" + vIdx).val();
	var xColName		 = $("#hidColName_" + vIdx).val();
	var xColType		 = $("#hidColType_" + vIdx).val();
	var xColFormatTarget = $("#hidFormatTarget_" + vIdx).val();
	var xAddCount = $("#hidAddCount").val() - 0;
	
	var xClone = $("#tbodyAddBase > *").clone();
	<%'項目順%>
	xClone.find(".txtOrder").removeAttr("disabled");
	xClone.find(".txtOrder").attr("name","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").attr("id","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").val(asjGetNextOrder());
	<%'項目名%>
	xClone.find(".ColName").html(xColName);
	xClone.find(".hidViewColName").attr("name","hidAddViewColName_"+xAddCount);
	xClone.find(".hidViewColName").attr("id","hidAddViewColName_"+xAddCount);
	xClone.find(".hidViewColName").val(xColName);
	<%'項目型%>
	xClone.find(".hidColType").attr("name","hidAddColType_"+xAddCount);
	xClone.find(".hidColType").attr("id","hidAddColType_"+xAddCount);
	xClone.find(".hidColType").val(xColType);
	<%'固定区分%>
	xClone.find(".hidColFixType").attr("name","hidAddColFixType_"+xAddCount);
	xClone.find(".hidColFixType").attr("id","hidAddColFixType_"+xAddCount);
	xClone.find(".hidColFixType").val(xColFixType);
	<%'ﾌｫｰﾏｯﾄ対象%>
	xClone.find(".hidFormatTarget").attr("name","hidAddFormatTarget_"+xAddCount);
	xClone.find(".hidFormatTarget").attr("id","hidAddFormatTarget_"+xAddCount);
	xClone.find(".hidFormatTarget").val(xColFormatTarget);
	<%'追加する%>
	$("#tbodyChoiceList").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjChoiceAllColumn
'*	機能概要		: 全て追加ボタン押下時の処理
'*	引数			: なし
'*	戻り値			: 
'*	備考			:
'*	更新履歴        : Rev 18.8.1   No.18_034  売上データダウンロード項目追加の件②(s-853) by 松尾み 
'************************************************************************
%>
function asjChoiceAllColumn() {
    var xAddflg;
    var xMotocolname;
    var xChoicecolname;

	for(i=0; i<=$("#hidColumnMotoListCnt").val()-0-1; i++){
        xAddflg = 0;
        xMotocolname = $("#divColmnList #hidColName_"+i).val();
        
        <%'現在パターン選択されている項目にView項目名が一致するものがあるかを確認%>
        $("#divChoiceList .ChoicedViewColName").each(function() {
            xChoicecolname = $(this).val();
            if(xMotocolname == xChoicecolname){
                xAddflg = 1;        
            }
	    });
       
        <%'View項目名が一致するものが無ければ該当行を追加する%>
        if(xAddflg == 0){
            asjChoiceColumn(i);    
       }
       
    }
}
<%
'************************************************************************
'*	Javascript関数名: asjGetNextOrder
'*	機能概要		: 次の項目順取得
'*	引数			: なし
'*	戻り値			: 次の項目順
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'* 					: Rev 16.8.18  追加時の項目順を+1から+10するよう修正 by 藤本
'************************************************************************
%>
function asjGetNextOrder() {
	var xValue = 0;
	
	$(".txtOrder").each(function() {
		var xTmp = parseInt($(this).val());
		if (!isNaN(xTmp)) {
			if (xValue < xTmp) {
				xValue = xTmp;
			}
		}
	});
	xValue = xValue + 10;
	if (xValue > 9999) {
		xValue = 9999;
	}
	
	return xValue;
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjBackToSelect() {
	frmMain.hidDispMode.value = 1;
	frmMain.hidShoriMode.value = 0;
	frmMain.hidStep.value = 1;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjGoDetail
'*	機能概要		: 詳細設定ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'* 					: Rev 16.8.18  項目順に関してのチェックを修正 by 藤本
'************************************************************************
%>
var G_CON_DL_PATTEN_COLUMNS_MAX = <% = G_CON_DL_PATTEN_COLUMNS_MAX %>;

function asjGoDetail() {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric2_ById("txtOrder_" + xIdx,4,2)) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!cfValidateIsNumeric2_ById("txtAddOrder_" + xIdx,4,2)) {
					return false;
				}
			}
		}
	}
	var xCount = 0;
	xCount += $("#hidPatternDetailListCnt").val() - 0;
	xCount += $("#hidAddCount").val() - 0;
	xCount -= $("#hidRemoveCount").val() - 0;
	if (xCount == 0) {
		alert(MSG_ERR008_2);
		return;
	}
	if (xCount > G_CON_DL_PATTEN_COLUMNS_MAX) {
		alert(cfReplaceMessage(MSG_ERR011, "項目", G_CON_DL_PATTEN_COLUMNS_MAX));
		return;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 3;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveColumn
'*	機能概要		: 解除ボタン押下時の処理(追加分を除去）
'*	引数			: vObj：削除ボタンオブジェクト
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjRemoveColumn(vObj) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	var xTrObj = vObj.parentNode.parentNode;
	var xTbodyObj = vObj.parentNode.parentNode.parentNode;
	$(xTrObj).html("")
	xTbodyObj.removeChild(xTrObj);
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai_View2
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	     			: vMessageFlag：confirm出力ﾌﾗｸﾞ True:出力する False 出力しない
'*	備考			: View3用に同じような関数あり。「asjDeletePatternMeisai_View3」参照
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjDeletePatternMeisai_View2(vIdx, vMessageFlag) {
    if (vMessageFlag){
	    if (!confirm(MSG_COMF011)) {
		    return;
	    }
    }
	<%'削除フラグを立てる %>
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	<%'隠す %>
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
    $("#hidViewColName_" + vIdx).removeClass("ChoicedViewColName");
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveAllColumn
'*	機能概要		: 全て解除ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 18.7.26  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asjRemoveAllColumn() {
    if (!confirm("設定した項目を全て解除します。よろしいですか？")) {
		return;
	}
    <%'画面で追加した分を除去 %>
    $("#divChoiceList .addcolumn").each(function() {
		var xTrObj = this.parentNode.parentNode;
	    var xTbodyObj = this.parentNode.parentNode.parentNode;
	    $(xTrObj).html("")
	    xTbodyObj.removeChild(xTrObj);
	    $("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
	});
    <%'設定済み項目を除去 %>
    for(i=0; i<=$("#hidPatternDetailListCnt").val()-0-1; i++){
        if($("#hidMeisaiDeleted_" + i).val() == 0){
            <%'解除ボタン押下時の処理 %>
            asjDeletePatternMeisai_View2(i, false);
        }
    }

}
<%
End Sub
'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript_Sub_3
'*	機能概要		: 売上データパターン設定(詳細設定画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Sub asCreatePatternJavascript_Sub_3()
%>

$(function(){
	
	<%'定義処理 %>
	asjDefine();
	
	<%'初期読み込み処理 %>
	asjInitLoadMain();
})
<%
'************************************************************************
'*	Javascript関数名: asjDefine
'*	機能概要		: 定義処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjDefine() {
	<%'更新ボタン押下時処理 %>
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
}
<%
'************************************************************************
'*	Javascript関数名: asjInitLoadMain
'*	機能概要		: 初期読み込み処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjInitLoadMain() {
	$("#imgUpdate").show();
}
<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjUpdate() {
	if (!asjCheckUpdate(true)) {
		return false;
	}
<%		If Request("hidShoriMode") = "2" Then %>
	if (!confirm(MSG_COMF002)) {
<%		Else %>
	if (!confirm(MSG_COMF003)) {
<%		End If %>
		return false;
	}
	
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 1;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai_View3
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			: View2用に同じような関数あり。「asjDeletePatternMeisai_View2」参照
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjDeletePatternMeisai_View3(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	<%'削除フラグを立てる %>
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	<%'隠す %>
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToChoice
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjBackToChoice() {
	if (!asjCheckUpdate(false)) {
		return false;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.hidBackFlg.value = 1;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjOpenPopup_ConfigFormula
'*	機能概要		: 計算式設定ボタン押下時の処理
'*	引数			: vIdx：対象INDEX
'*	備考			: 
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asjOpenPopup_ConfigFormula(vIdx) {
	asHideMessage();
	
	$("#hidConfigFormulaLayerMeisai_Index").val(vIdx);
	$("#idConfigFormulaLayerMeisai_HeadColName").html($("#txtHeadColName_" + vIdx).val());
    if($("#hidCalcHiritsu_" + vIdx).val() == "<% cwStr(P_CON_CALC_JISSHI_KUBUN_AFTER_GROUPING) %>" ){
	    $("input[name=chkCulcHiritsu]").attr("checked","checked");
    }else{
	    $("input[name=chkCulcHiritsu]").attr("checked","");
    }
	
    <%'hidden値から値をセット%>
    asSet_HiddenToSel_CalcItem(vIdx,1,true,false);
    asSet_HiddenToSel_CalcItem(vIdx,2,true,true);
    asSet_HiddenToSel_CalcItem(vIdx,3,true,true);
    asSet_HiddenToSel_CalcItem(vIdx,4,true,true);
    asSet_HiddenToSel_CalcItem(vIdx,5,true,true);
    asSet_HiddenToSel_CalcItem(vIdx,6,false,true);
    <%'閉じる前の確認要求のメッセージの表示条件をセット(共通関数を上書き) '%>
    asSet_ClosePopUpMsg_FormatFormula();

	asjFormatFormula_ConfigFormula();
    
	cfOpenPopup("divConfigFormulaLayer", undefined, 620);

}

<%'
'************************************************************************
'*  JS関数名    : asSet_ClosePopUpMsg_FormatFormula
'*  機能概要    : レイヤ閉じる際に変更が有った場合のみにメッセージを出すよう共通関数を上書き
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
var xDefaultVal = [];

function asSet_ClosePopUpMsg_FormatFormula() {

    <%' レイヤオープン時に初期値をjsのグローバル変数にセットしておく(レイヤを閉じるときに比較するため)'%>
    xDefaultVal["chkCulcHiritsu"] = $("input[name=chkCulcHiritsu]:checked").val();
    for( xIdx=1 ; xIdx <= 6 ; xIdx++ ){
        xDefaultVal["CalcName" + xIdx] = $("#selConfigFormulaLayerMeisai_CalcName" + xIdx).val();
        xDefaultVal["Input" + xIdx] = $("#txtConfigFormulaLayerMeisai_Input" + xIdx).val();
        if( xIdx < 6 ){     <%' 左かっこと演算子がある行は1から5 '%>
            xDefaultVal["LeftKakko" + xIdx] = $("#selConfigFormulaLayerMeisai_LeftKakko" + xIdx).val();
            xDefaultVal["Operater" + xIdx] = $("#selConfigFormulaLayerMeisai_Operater" + xIdx).val();
        }
        if( xIdx > 1 ){     <%' 右かっこがある行は2から6 '%>
            xDefaultVal["RightKakko" + xIdx] = $("#selConfigFormulaLayerMeisai_RightKakko" + xIdx).val();
        }
    }
        
    <%'閉じる前の確認要求(共通関数を上書き) '%>
    cfConfirmClosePopup = function() {
        var xFlgModify = false;
        <%' 計算式項目1～6までをチェックし１つでも変更があれば変更フラグを立てる'%>
        for( xIdx=1 ; xIdx <= 6 ; xIdx++ ){
            if ($("#selConfigFormulaLayerMeisai_CalcName" + xIdx).val() !== xDefaultVal["CalcName" + xIdx]) {
                xFlgModify = true;
                break;
            }
            if ($("#txtConfigFormulaLayerMeisai_Input" + xIdx).val() !== xDefaultVal["Input" + xIdx]) {
                xFlgModify = true;
                break;
            }
            if( xIdx < 6 ){     <%' 左かっこと演算子がある行は1から5 '%>
                if ($("#selConfigFormulaLayerMeisai_LeftKakko" + xIdx).val() !== xDefaultVal["LeftKakko" + xIdx]) {
                    xFlgModify = true;
                    break;
                }
                if ($("#selConfigFormulaLayerMeisai_Operater" + xIdx).val() !== xDefaultVal["Operater" + xIdx]) {
                    xFlgModify = true;
                    break;
                }
            }
            if( xIdx > 1 ){     <%' 右かっこがある行は2から6 '%>
                if ($("#selConfigFormulaLayerMeisai_RightKakko" + xIdx).val() !== xDefaultVal["RightKakko" + xIdx]) {
                    xFlgModify = true;
                    break;
                }
            }

        }
        if($("input[name=chkCulcHiritsu]:checked").val() !== xDefaultVal["chkCulcHiritsu"] ){
            xFlgModify = true;
        }

        <%' 変更チェック終了後、変更フラグが立っていれば閉じる前確認メッセージを表示する '%>
        if (xFlgModify) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }
        cfConfirmClosePopup = function() {return true};
        return true;
    };
}

<%
'************************************************************************
'*	Javascript関数名: asSet_HiddenToSel_CalcItem
'*	機能概要		: 計算項目１～６のセレクトの値へhidden値をもとにセットする処理
'*	引数			: vKomokuIdx         : ﾊﾟﾀｰﾝ詳細における計算式のインデックス
'*	    			: vCalcItemIdx       : 計算式項目におけるインデックス(１～６）
'*	    			: vIsExistLeftKakko  : 左かっこが存在する計算式項目かどうか
'*	    			: vIsExistRightKakko : 右かっこが存在する計算式項目かどうか
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asSet_HiddenToSel_CalcItem( vKomokuIdx , vCalcItemIdx , vIsExistLeftKakko , vIsExistRightKakko ){

    $("#selConfigFormulaLayerMeisai_CalcName" + vCalcItemIdx).val($("#hidCalcName" + vCalcItemIdx + "_" + vKomokuIdx).val());

    <%'活性非活性制御(入力値以外であれば入力値用テキスト入力不可)'%>
    asjTxtDisabled(vCalcItemIdx);

	if($("#hidCalcName" + vCalcItemIdx + "_" + vKomokuIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		<%'「(入力値)」が選択されている場合は、入力値をセット%>
		$("#txtConfigFormulaLayerMeisai_Input" + vCalcItemIdx).val($("#hidCalcInput" + vCalcItemIdx + "_" + vKomokuIdx).val());
    }else{
		$("#txtConfigFormulaLayerMeisai_Input" + vCalcItemIdx).val("");
    }
		
	if( vCalcItemIdx < 6 ){
        //演算子の値が0以外であればhiddenの演算子を設定、0の場合は初期値の1(演算子"+")をセット
        if( $("#hidOperater" + vCalcItemIdx + "_" + vKomokuIdx).val() != "0" ){
	        $("#selConfigFormulaLayerMeisai_Operater" + vCalcItemIdx).val($("#hidOperater" + vCalcItemIdx + "_" + vKomokuIdx).val());
        }else{
	        $("#selConfigFormulaLayerMeisai_Operater" + vCalcItemIdx).val("1");
        }
	}
	if( vIsExistLeftKakko ){
		$("#selConfigFormulaLayerMeisai_LeftKakko" + vCalcItemIdx).val($("#hidLeftKakko" + vCalcItemIdx + "_" + vKomokuIdx).val());
	}
	if( vIsExistRightKakko ){
		$("#selConfigFormulaLayerMeisai_RightKakko" + vCalcItemIdx).val($("#hidRightKakko" + vCalcItemIdx + "_" + vKomokuIdx).val());
	}

}

<%
'************************************************************************
'*	Javascript関数名: asjCheckUpdate
'*	機能概要		: 更新処理呼び出し前チェック処理
'*	引数			: vUpdate：更新時true
'*	戻り値			: チェック結果
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
%>
function asjCheckUpdate(vUpdate) {
var xVal;
var xVal2;

	<%'ＤＬパターン名のSQLチェック・必須チェック・長さチェック%>
	if (!cfValidateSQL_ById("txtDLPatternName")) {
		return false;
	}
	if (!cfValidateIsBlank_ById("txtDLPatternName", "ＤＬパターン名")) {
		return false;
	}
	if (!cfValidateLength_ById("txtDLPatternName", 30)) {
		return false;
	}
	
	<%'ＤＬファイル名のファイル名チェック・中括弧有無チェック・必須チェック・長さチェック%>
	if (!cfValidateSQL_ById("txtDLFileName")) {
		return false;
	}
	if (!cfValidateBracket_ById("txtDLFileName")) {
		return false;
	}
	if (!cfValidateFileName_ById("txtDLFileName")) {
		return false;
	}
	if (!cfValidateIsBlank_ById("txtDLFileName", "ＤＬファイル名")) {
		return false;
	}
	if (!cfValidateLength_ById("txtDLFileName", 30)) {
		return false;
	}
	
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				return false;
			}
		}
		
		<%'ヘッダ項目名のSQLチェック・カンマチェック・長さチェック%>
		if (!cfValidateSQL_ById("txtHeadColName_" + xIdx)) {
			return false;
		}
		if (!cfValidateComma_ById("txtHeadColName_" + xIdx)) {
			return false;
		}
		if (!cfValidateLength_ById("txtHeadColName_" + xIdx, 50)) {
			return false;
		}
		
		<%'文字型の場合のチェック（集計不可・小数桁無効）%>
		xVal = $("#selColType_" + xIdx).val();
		if (xVal == 1) {
			if ($("#chkIsSummary_" + xIdx).is(":checked")) {
				<%'文字型の場合、集計できません。%>
				alert(MSG_ERR017);
				$("#selColType_" + xIdx).get()[0].focus();
				return false;
			}
			if ($("#txtColScale_" + xIdx).val() != "") {
				<%'文字型の場合、小数桁数は入力できません。%>
				alert(MSG_ERR018);
				$("#selColType_" + xIdx).get()[0].focus();
				return false;
			}
		}
		
		<%'桁数の必須チェック（固定長時のみ）%>
		if ($("input[name=rdoOutputType]:checked").val() - 1 > 0) {
			if (!cfValidateIsBlank_ById("txtColLength_" + xIdx, "桁数")) {
				return false;
			}
		}
		
		<%'データ切捨て桁数の数値チェック・負数チェック（空白は許可）%>
		xVal = $("#txtKirisuteKeta_" + xIdx).val();
		
		if ($("#txtKirisuteKeta_" + xIdx).size() != 0) {
			
			if (xVal != "") {
		
				if (!cfValidateIsNumeric2_ById("txtKirisuteKeta_" + xIdx, 3, 0)) {
					return false;
				}
				
				if (xVal < 0) {
					alert(MSG_ERR003_1);
					$("#txtKirisuteKeta_" + xIdx).get()[0].focus();
					return false;
				}				
				if (xVal < 1) {
					alert("1以上を入力してください");
					$("#txtKirisuteKeta_" + xIdx).get()[0].focus();
					return false;
				}
							
			}


			if ($("#selKirisuteBubun_" + xIdx).val() != "0") {
				if ($("#txtKirisuteKeta_" + xIdx).val() == "" || $("#selKirisuteHoho_" + xIdx).val() == "0") {
					alert("データ切捨て項目は全て入力してください");
					$("#selKirisuteBubun_" + xIdx).get()[0].focus();
					return false;
				}
			}
			
			if ($("#txtKirisuteKeta_" + xIdx).val() != "") {
				if ($("#selKirisuteBubun_" + xIdx).val() == "0" || $("#selKirisuteHoho_" + xIdx).val() == "0") {
					alert("データ切捨て項目は全て入力してください");
					$("#selKirisuteBubun_" + xIdx).get()[0].focus();
					return false;
				}
			}			

			if ($("#selKirisuteHoho_" + xIdx).val() != "0") {
				if ($("#selKirisuteBubun_" + xIdx).val() == "0" || $("#txtKirisuteKeta_" + xIdx).val() == "") {
					alert("データ切捨て項目は全て入力してください");
					$("#selKirisuteBubun_" + xIdx).get()[0].focus();
					return false;
				}
			}			

		}
				
				
		<%'桁数の数値チェック・負数チェック（空白は許可）%>
		xVal = $("#txtColLength_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric2_ById("txtColLength_" + xIdx, 3, 0)) {
				return false;
			}
			if (xVal < 0) {
				alert(MSG_ERR003_1);
				$("#txtColLength_" + xIdx).get()[0].focus();
				return false;
			}
		}
		
		<%'小数部桁数の数値チェック・負数チェック（空白は許可）%>
		xVal = $("#txtColScale_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric2_ById("txtColScale_" + xIdx, 1, 0)) {
				return false;
			}
			if (xVal < 0) {
				alert(MSG_ERR003_1);
				$("#txtColScale_" + xIdx).get()[0].focus();
				return false;
			}
		}
		
		if ($("#hidColFixType_" + xIdx).val() == 4) {
			<%'固定値のSQLチェック・カンマチェック・長さチェック%>
			if (!cfValidateSQL_ById("txtColFixValue_" + xIdx)) {
				return false;
			}
			if (!cfValidateComma_ById("txtColFixValue_" + xIdx)) {
				return false;
			}
			if (!cfValidateLength_ById("txtColFixValue_" + xIdx, 30)) {
				return false;
			}
		}

        <%' 計算式の設定必須チェック '%>
		if ($("#hidColFixType_" + xIdx).val() == "<% cwStr(P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE) %>") {
            if( $("#hidCalcName1_" + xIdx).val() == "" 
               && $("#hidCalcName2_" + xIdx).val() == "" 
                 && $("#hidCalcName3_" + xIdx).val() == "" 
                   && $("#hidCalcName4_" + xIdx).val() == "" 
                     && $("#hidCalcName5_" + xIdx).val() == ""
                        && $("#hidCalcName6_" + xIdx).val() == ""){
                alert("計算式を設定してください。\n※計算式が不要な場合は『解除』を行ってください。");
				return false;
            }
        }

		<%'CD指定の必須チェック・数値チェック・負数チェック%>
		xVal = $("#txtCdDes_" + xIdx).val();
		if (xVal === "") {
			alert("CD指定を入力してください。");
			$("#txtCdDes_" + xIdx).get()[0].focus();
			return false;
		}
		if ($("#txtCdDes_" + xIdx).length !== 0) {
			if (!cfValidateIsNumeric2_ById("txtCdDes_" + xIdx, 8, 0)) {
				return false;
			}
			if (xVal < 0) {
				alert(MSG_ERR003_1);
				$("#txtCdDes_" + xIdx).get()[0].focus();
				return false;
			}
		}

		<%'ソート順桁数の数値チェック・負数チェック（空白は許可）%>
		xVal = $("#txtSort_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric2_ById("txtSort_" + xIdx, 3, 0)) {
				return false;
			}
			
			if (xVal < 0) {
				alert(MSG_ERR003_1);
				$("#txtSort_" + xIdx).get()[0].focus();
				return false;
			}
		}
				
		
		<%'ソート順必須チェック%>
		if ($("#selSortType_" + xIdx).val() != "0" && ($("#txtSort_" + xIdx).val() == "")) {
			alert("優先順位を入力してください");
			$("#txtSort_" + xIdx).get()[0].focus();
			return false;
		}	
		
		if ($("#txtSort_" + xIdx).val() != "" && ($("#selSortType_" + xIdx).val() == "0")) {
			alert("ソート順方法を選択してください");
			$("#selSortType_" + xIdx).get()[0].focus();
			return false;
		}	

	}
	
	<%'ソート順重複チェック%>
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		<%'解除行はとばす%>
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 0) {
		
			xVal = $("#txtSort_" + xIdx).val();
		
			if (xVal != "") {
				for (xIdx2 = 0; xIdx2 < $("#hidPatternDetailListCnt").val(); xIdx2++) {
					<%'解除行はとばす%>
					if ($("#hidMeisaiDeleted_" + xIdx2).val() == 0) {
						xVal2 = $("#txtSort_" + xIdx2).val();
						if ((xVal == xVal2) && (xIdx != xIdx2)) {
							alert("優先順位が重複しています");
							$("#txtSort_" + xIdx2).get()[0].focus();
							return false;				
						}
					}
				}			
			}
		}
	}
	
	
	if (vUpdate) {
		var xCount = 0;
		xCount += $("#hidPatternDetailListCnt").val() - 0;
		xCount += $("#hidAddCount").val() - 0;
		xCount -= $("#hidRemoveCount").val() - 0;
		if (xCount == 0) {
			alert(MSG_ERR008_2);
			return false;
		}
	}
	
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjTxtDisabled
'*	機能概要		: 入力値項目の活性・非活性処理
'*	引数			: vIdx:インデックス
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asjTxtDisabled(vIdx){

    if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
        <%'「(入力値)」が選択された場合、入力項目を活性化%>
		$("#txtConfigFormulaLayerMeisai_Input" + vIdx).attr("disabled", false);
		$("#txtConfigFormulaLayerMeisai_Input" + vIdx).removeClass("txtDisabled");
    }else{
        <%'「(入力値)」以外が選択された場合、入力項目を非活性化%>
		$("#txtConfigFormulaLayerMeisai_Input" + vIdx).attr("disabled", true);
		$("#txtConfigFormulaLayerMeisai_Input" + vIdx).addClass("txtDisabled");
    }
}
<%
'************************************************************************
'*	Javascript関数名: asjFormatFormula_ConfigFormula
'*	機能概要		: 計算式再編集処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asjFormatFormula_ConfigFormula() {
    var xHeadColName = $("#idConfigFormulaLayerMeisai_HeadColName").html();   <%' 計算式の設定元カラム名 '%>
	var xFormula = "";      <%'表示用計算式の格納変数 %>
	
	for (var xIdx = 1; xIdx <= 6; xIdx++) {
	    if (!afValidateSelectInput(xIdx)) {
	        break;
	    }
	    xFormula += afGetOperator(xIdx - 1);    //←演算子の取得
	    xFormula += afGetLeftBracket(xIdx);     //←左かっこの取得
	    xFormula += afGetInput(xIdx);           //←選択値・入力値の取得
	    xFormula += afGetRightBracket(xIdx);    //←右かっこの取得
	}
	if (xFormula == "") {
	    xFormula += "0";
	}

	$("#idConfigFormulaLayerMeisai_Formula").html(xHeadColName + " = " + xFormula); <%'表示用 %>
    $("#idConfigFormulaLayerMeisai_Formula").val(xFormula);              <%'値引継・入力チェック用 %>
}

<%
'************************************************************************
'*	Javascript関数名: asjGetOperator
'*	機能概要		: 演算子の変換処理
'*	引数			: vIdx：インデックス
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function afGetOperator(vIdx) {
	switch ($("#selConfigFormulaLayerMeisai_Operater" + vIdx).val() - 0) {
	case 1:
		return " ＋ ";
	case 2:
		return " － ";
	case 3:
		return " × ";
	case 4:
		return " ÷ ";
    default:
        return "";
	}
}

<%
'************************************************************************
'*	Javascript関数名: afGetLeftBracket
'*	機能概要		: 左かっこの取得処理
'*	引数			: vIdx：インデックス
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function afGetLeftBracket(vIdx) {
	switch ($("#selConfigFormulaLayerMeisai_LeftKakko" + vIdx).val() - 0) {
	case 1:
		return "(";
	case 2:
		return "((";
	case 3:
		return "(((";
    case 4:
		return "((((";
    default:
        return "";
	}
}

<%
'************************************************************************
'*	Javascript関数名: afGetRightBracket
'*	機能概要		: 右かっこの取得処理
'*	引数			: vIdx：インデックス
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*	        		: Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function afGetRightBracket(vIdx) {
	switch ($("#selConfigFormulaLayerMeisai_RightKakko" + vIdx).val() - 0) {
	case 1:
		return ")";
	case 2:
		return "))";
	case 3:
		return ")))";
    case 4:
		return "))))";
    default:
        return "";
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjGetInput
'*	機能概要		: 計算項目取得処理
'*	引数			: vIdx：該当計算項目1～6
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function afGetInput(vIdx) {
	<%'計算項目で"(入力値)"が選択されている場合は入力値を取得 %>
	if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		return $("#txtConfigFormulaLayerMeisai_Input" + vIdx).val();
    }else{
		return $("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val()
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjGetInputVal
'*	機能概要		: 計算項目取得処理(計算式Value値用)
'*	引数			: vIdx：該当計算項目1～6
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asjGetInputVal(vIdx) {

    var jCalcName = $("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val();
    var jWorkType = $("#hidWorkType").val();                    <%'勤怠ﾊﾟﾀｰﾝ %>
    var jSetItemName = $("#hidSetItemName").val();

	<%'計算項目で"(入力値)"が選択されている場合は入力値を取得 %>
	return $("#txtConfigFormulaLayerMeisai_Input" + vIdx).val();
}
<%
'************************************************************************
'*	Javascript関数名: afValidateSelectInput
'*	機能概要		: 入力値の必須チェック
'*	引数			: vIdx：該当計算項目1～6
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function afValidateSelectInput(vIdx) {

    if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() != ""){
        if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() != "<%=P_CON_LABEL_INPUT %>"){
            <%'計算項目が「(入力値)」以外で選択されている %>
            return true;
        }else{
            if($.trim($("#txtConfigFormulaLayerMeisai_Input" + vIdx).val()) != ""){
                <%'計算項目が「(入力値)」で選択されており、入力値が入力されている %>
                return true;
            }
        }
    }
    return false;
}
<%
'************************************************************************
'*	Javascript関数名: asjSave_ConfigFormula
'*	機能概要		: 設定ボタン押下時の処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asjSave_ConfigFormula() {

    var xIdx;
    var xLeftCnt = 0;
    var xRightCnt = 0;
    var xWkFormula = "";
    var xSerachIdx = 0;
	var xIdx2 = 0;

	<%'入力チェック%>
	if(!asjInput_Check()){
		return false;
    }

	<%'値引継%>
	var xIdx = $("#hidConfigFormulaLayerMeisai_Index").val();

    <%'hidden値へ値を保存%>
    asSet_SelToHidden_CalcItem(xIdx,1,true,false);
    asSet_SelToHidden_CalcItem(xIdx,2,true,true);
    asSet_SelToHidden_CalcItem(xIdx,3,true,true);
    asSet_SelToHidden_CalcItem(xIdx,4,true,true);
    asSet_SelToHidden_CalcItem(xIdx,5,true,true);
    asSet_SelToHidden_CalcItem(xIdx,6,false,true);
    
    if($("input[name=chkCulcHiritsu]:checked").val() == "<% cwStr(P_CON_CALC_JISSHI_KUBUN_AFTER_GROUPING) %>" ){    
        $("#hidCalcHiritsu_" + xIdx).val("<% cwStr(P_CON_CALC_JISSHI_KUBUN_AFTER_GROUPING) %>")
    }else{
        $("#hidCalcHiritsu_" + xIdx).val("<% cwStr(P_CON_CALC_JISSHI_KUBUN_BEFORE_GROUPING) %>")
    }

	var xMessage = "計算式を一時保存しました。"
	if ($("#idConfigFormulaLayerMeisai_HeadColName").html() != "") {
		xMessage = "ヘッダ項目名：" + $("#idConfigFormulaLayerMeisai_HeadColName").html() + "　" + xMessage;
	}
    asShowMessage(xMessage);

    <% ' 閉じる前の確認関数をリセット ' %>
	cfConfirmClosePopup = function() {return true};
	cfClosePopup();
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asSet_SelToHidden_CalcItem
'*	機能概要		: 計算項目１～６のセレクトの値をhidden値にセットする処理
'*	引数			: vKomokuIdx         : ﾊﾟﾀｰﾝ詳細における計算式のインデックス
'*	    			: vCalcItemIdx       : 計算式項目におけるインデックス(１～５）
'*	    			: vIsExistLeftKakko  : 左かっこが存在する計算式項目かどうか
'*	    			: vIsExistRightKakko : 右かっこが存在する計算式項目かどうか
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asSet_SelToHidden_CalcItem( vKomokuIdx , vCalcItemIdx , vIsExistLeftKakko , vIsExistRightKakko ){

	$("#hidCalcName" + vCalcItemIdx + "_" + vKomokuIdx).val($("#selConfigFormulaLayerMeisai_CalcName" + vCalcItemIdx).val());
    <%'計算項目が"(入力値)"の場合のみ入力値を引き継ぐ(それ以外は空文字)%>
    if ($("#selConfigFormulaLayerMeisai_CalcName" + vCalcItemIdx).val() == "<%=P_CON_LABEL_INPUT %>") {
	    $("#hidCalcInput" + vCalcItemIdx + "_" + vKomokuIdx).val($("#txtConfigFormulaLayerMeisai_Input" + vCalcItemIdx).val());
    }else{
	    //$("#hidCalcInput" + vCalcItemIdx + "_" + vKomokuIdx).val("");
	}
    if( vCalcItemIdx < 6 ){
        $("#hidOperater" + vCalcItemIdx + "_" + vKomokuIdx).val($("#selConfigFormulaLayerMeisai_Operater" + vCalcItemIdx).val());
    }
    if( vIsExistLeftKakko ){
        $("#hidLeftKakko" + vCalcItemIdx + "_" + vKomokuIdx).val($("#selConfigFormulaLayerMeisai_LeftKakko" + vCalcItemIdx).val());
    }
    if( vIsExistRightKakko ){
        $("#hidRightKakko" + vCalcItemIdx + "_" + vKomokuIdx).val($("#selConfigFormulaLayerMeisai_RightKakko" + vCalcItemIdx).val());
    }
}


<%
'************************************************************************
'*	Javascript関数名: asjInput_Check
'*	機能概要		: 計算項目追加レイヤーの入力チェック処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*	        		: Rev 18.8.2  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
%>
function asjInput_Check() {
	
	var $xValCalc1 = $("#selConfigFormulaLayerMeisai_CalcName1");
	var $xValCalc2 = $("#selConfigFormulaLayerMeisai_CalcName2");
	var $xValCalc3 = $("#selConfigFormulaLayerMeisai_CalcName3");
	var $xValCalc4 = $("#selConfigFormulaLayerMeisai_CalcName4");
	var $xValCalc5 = $("#selConfigFormulaLayerMeisai_CalcName5");
    var $xValCalc6 = $("#selConfigFormulaLayerMeisai_CalcName6");
	
    <%'計算項目設定不正チェック  (必須選択チェック)%>
	if ( $xValCalc1.val() == "") {
	    alert(cfReplaceMessage(MSG_ERR001, "計算項目１"));
	    $xValCalc1.focus();
		return false;
	}
    if (($xValCalc2.val() == "") && ($xValCalc3.val() != "" || $xValCalc4.val() != "" || $xValCalc5.val() != "" || $xValCalc6.val() != "") ) {
	    alert(cfReplaceMessage(MSG_ERR001, "計算項目２"));
	    $xValCalc2.focus();
		return false;
	}
	if (($xValCalc3.val() == "") && ($xValCalc4.val() != "" || $xValCalc5.val() != "" || $xValCalc6.val() != "") ) {
	    alert(cfReplaceMessage(MSG_ERR001, "計算項目３"));
	    $xValCalc3.focus();
		return false;
	}
	if (($xValCalc4.val() == "") && ($xValCalc5.val() != "" || $xValCalc6.val() != "") ) {
	    alert(cfReplaceMessage(MSG_ERR001, "計算項目４"));
	    $xValCalc4.focus();
		return false;
	}
	if ($xValCalc5.val() == "" && $xValCalc6.val() != "") {
	    alert(cfReplaceMessage(MSG_ERR001, "計算項目５"));
	    $xValCalc5.focus();
		return false;
	}

    <%' 計算項目１～６までに含まれる"(入力値)"のチェック %>
	for (xIdx = 1; xIdx <= 6; xIdx++) {
	    <%'計算項目が"(入力値)"の場合 %>
	    if($("#selConfigFormulaLayerMeisai_CalcName" + xIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
	        <%'必須チェック %>
	        if ($.trim($("#txtConfigFormulaLayerMeisai_Input" + xIdx).val()) == "") {
	            alert("値を入力してください。");
	            $("#txtConfigFormulaLayerMeisai_Input" + xIdx).focus();
		        return false;
	        }
	        <%'桁数・数値チェック %>
	        if (!cfValidateIsNumeric2_ById("txtConfigFormulaLayerMeisai_Input" + xIdx, 7, 2)) {
		        return false;
	        }
		    <%'1以上チェック%>
		    if ($("#txtConfigFormulaLayerMeisai_Input" + xIdx).val() - 0 < 0.01){
			    alert( "0より大きい数値を入力してください。");
			    $("#txtConfigFormulaLayerMeisai_Input" + xIdx).focus();
			    return false;
		    }
	    }
    }

	<%'左右の括弧の数をチェック%>
    var xFormulaText = $("#idConfigFormulaLayerMeisai_Formula").val();
	xLeftCnt = (xFormulaText.match(/\(/g)||[]).length;
	xRightCnt = (xFormulaText.match(/\)/g)||[]).length;
	
	if(xLeftCnt != xRightCnt){
	    alert("左右の括弧の数が正しくありません。");
	    $("#selConfigFormulaLayerMeisai_LeftKakko1").focus();
	    return false;
	}

	<%'左右の括弧の整合性をチェック%>
	var xFomulaLen = 0;
	var xWkVal;
	
	xRightCnt = 0;
	xLeftCnt = 0;
	
	xFomulaLen = xFormulaText.length
	
	for (xIdx = 0; xIdx <= xFomulaLen; xIdx++) {
	    xWkVal = xFormulaText.charAt(xIdx)
        if (xWkVal == "("){
            xLeftCnt = xLeftCnt + 1;
        }
        
        if (xWkVal == ")"){
            xRightCnt = xRightCnt + 1;
            if(xRightCnt > xLeftCnt){
	            alert("括弧の指定が正しくありません。");
	            $("#selConfigFormulaLayerMeisai_LeftKakko1").focus();
	            return false;
            }
        }
    }

	return true;

}


<%
'************************************************************************
'*  JS関数名    : asShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
}
<%
'************************************************************************
'*  JS関数名    : asHideMessage
'*  機能概要    : メッセージを非表示にする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asHideMessage() {
    $("#spanJyokenMessage").html("");
    $("#idCommonMessageBlock").hide();
}
<%'
'************************************************************************
'*	Javascript関数名: asCheckConvertKbn
'*	機能概要		: 変換区分をチェックして集計の状態を変更する
'*	引数			: vIdx：レコード識別子
'*	備考			:
'*	更新履歴		: Rev 22.12.21 V2A9-405 レスポンス向上対応（s-1180）新規作成 by 白水
'************************************************************************
%>
function asCheckConvertKbn(vIdx) {
    if ($("#selConvKbn_" + vIdx).val() == "") {
        $("#chkIsSummary_" + vIdx).prop("disabled", false);
    } else {
        $("#chkIsSummary_" + vIdx).prop("checked", false)
                                  .prop("disabled", true);
    }
}
<%
End Sub
%>
