<!-- changeDenpyo_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_ChangeDenpyo_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_InputBikou_Layer()
'*  機能概要    : 発注書備考入力レイヤーのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'************************************************************************

	'--------------------------------------------------
	' 発注書備考入力レイヤーJS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apChangeDenpyoParameter;
var apChangeNouhinbi;

$(function(){
	<%'ParameterObj取得 '%>
	apChangeDenpyoParameter = cfCreateParameterObj("frmChangeDenpyo");
	apChangeDenpyoParameter.addFormDefById("strWorkCreateDate");
	apChangeNouhinbi = cfCreateDateObj("dateChangeNouhinbi","納品日","<%=apdateNouhinbi %>","<%=Year(Now) %>","<%=Year(Now)+1 %>");
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idChangeDenpyoLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgInsert_ChangeDenpyo":	<%'『登録』（コマンド） '%>
				<%'入力値を検証する '%>
				if (!afValidateInput_ChangeDenpyo()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'登録実行 '%>
				asInsert_ChangeDenpyo(xName);
				break;
			case "imgChangeNouhinbi_Calender": <%'『納品日』（カレンダー）' %>
			    apChangeNouhinbi.showCalendar();
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'閉じる前の確認要求(共通関数を上書き) '%>
	cfConfirmClosePopup = function() {
		var xFlgModify = false;
	    if ($("#strHacchuMotoDenpyoNumber").val() == undefined) {
	        return true;
	    }
		var $xY = $("#dateChangeNouhinbi_Y");
		var $xM = $("#dateChangeNouhinbi_M");
		var $xD = $("#dateChangeNouhinbi_D");
	    if ($("#strHacchuMotoDenpyoNumber").val() !== $("#lblstrHacchuMotoDenpyoNumber").text()) {
            xFlgModify = true;
	    }
        if ($xY.val() + "/" + $xM.val() + "/" + $xD.val() !== ($("#lblChangeNouhinbi").text()).substring(0,10)) {
            xFlgModify = true;
        }	    
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};

	<%'カレンダーの設定 '%>
	$("#dateChangeNouhinbi_Y, #dateChangeNouhinbi_M, #dateChangeNouhinbi_D").change(apChangeNouhinbi.setWeekName);
		
	<%'レイヤ表示初期化処理 '%>
	asInitialize_ChangeDenpyo(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*  JS関数名    : asInitialize_ChangeDenpyo
'*  機能概要    : レイヤ表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
%>
function asInitialize_ChangeDenpyo(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化 '%>
		frmChangeDenpyo.reset();
	}
	<%'クッキー値の適用...今回対象無し '%>
	<%'表示制御 '%>
	apChangeNouhinbi.setWeekName();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_ChangeDenpyo
'*  機能概要    : 入力検索条件を検証する
'*  引数        : vName : 押下コマンド名
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'************************************************************************
%>
function afValidateInput_ChangeDenpyo(){
	var $xObj;
	
	<%'発注元伝票番号：禁則チェック・半角英数チェック・半角文字数チェック(18) '%>
	$xObj = $("#strHacchuMotoDenpyoNumber");
	cfValidateSQL_jQueryObj($xObj);
	if ($xObj.val() !== "") {
		if (!cfValidateHankakuLength_jQueryObj($xObj, 18)) {
			return false;
		}
	}
	
	<%'納品日：日付妥当性チェック・過去日付チェック'%>
	<%
	Dim xBaseDate	'4時より前は前日を基準日とする'
	xBaseDate = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))
	%>
	var $xY = $("#dateChangeNouhinbi_Y");
	var $xM = $("#dateChangeNouhinbi_M");
	var $xD = $("#dateChangeNouhinbi_D");
	if ($xY.val() != "" && $xM.val() != "" && $xD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xY, $xM, $xD)) {
			return false;
		}
		if ($xY.val() + "/" + $xM.val() + "/" + $xD.val() < "<% = xBaseDate %>") {
			alert("納品日に過去日は入力できません。");
			$xY.focus();
			return false;
		}
	}

	<%'変更後情報の入力チェック：変更前と後で相違があるかどうかをチェック'%>
	if ($xObj.val() == $("#lblstrHacchuMotoDenpyoNumber").text()) {
	    if ($xY.val() + "/" + $xM.val() + "/" + $xD.val() == ($("#lblChangeNouhinbi").text()).substring(0,10)) {
	        alert("変更前と変更後の情報が同じです。");
	        return false;
	    }
	}
		
	return true;
}
<%'
'************************************************************************
'*  JS関数名    : asInsert_ChangeDenpyo
'*  機能概要    : 登録処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
%>
function asInsert_ChangeDenpyo(vObjId){
	var xDataMap = apChangeDenpyoParameter.getDataMap();
	xDataMap["lngNouhinsakiKigyoCd"]        = xDataMap["hidlngNouhinsakiKigyoCd"];
	xDataMap["intNouhinsakiTenpoCd"]        = xDataMap["hidintNouhinsakiTenpoCd"];
	xDataMap["strNouhinsakiName"]           = xDataMap["hidstrNouhinsakiName"];	
	xDataMap["lngShiiresakiCd"]             = xDataMap["hidlngShiiresakiCd"];
	xDataMap["strShiiresakiName"]           = xDataMap["hidstrShiiresakiName"];
    xDataMap["strDenpyoNumber"]             = $("#lblstrHacchuMotoDenpyoNumber").text();
	xDataMap["strNouhinbi"]                 = ($("#lblChangeNouhinbi").text()).substring(0,10);	
	xDataMap["strNewDenpyoNumber"]          = $("#strHacchuMotoDenpyoNumber").val();
	xDataMap["strNewNouhinbi"]              = $("#dateChangeNouhinbi_Y").val() + "/" +$("#dateChangeNouhinbi_M").val() + "/" + $("#dateChangeNouhinbi_D").val();

	asDebugShowMap(xDataMap, "asInsert_ChangeDenpyo")
	
    $("#divMessage_DenpyoChange").html("");
	$("#divMessage_DenpyoChange").load
		(  "../tnf000/changeDenpyo_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asInsert_ChangeDenpyo_CallBack(text, status);}
		);    
}

function asInsert_ChangeDenpyo_CallBack(text,status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
        apMeisaiParameter.initialize();
	    apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
	    apMeisaiParameter.addFormDefById("hidlngNouhinsakiKigyoCd");
	    apMeisaiParameter.addFormDefById("hidintNouhinsakiTenpoCd");
	    apMeisaiParameter.addFormDefById("hidstrNouhinsakiName");
	    apMeisaiParameter.addFormDefById("hidlngShiiresakiCd");
	    apMeisaiParameter.addFormDefById("hidstrShiiresakiName");
	    apMeisaiParameter.addFormDefById("strChokkinHacchuShimeTime");
	    apMeisaiParameter.addFormDefById("strChokkinHacchuShimeDate");
	    apMeisaiParameter.addFormDefById("strChokkinHacchuShimeWeek");
	    apMeisaiParameter.addFormDefById("strBeforeDenpyoNumber");
	    apMeisaiParameter.addFormDefById("dateBeforeNouhinbi");
	    	    
		var xDataMap = apMeisaiParameter.getDataMap();    

	    var xintResultCode = $("#hidintResultCode").val();
	    var xstrDenpyoNumber = $("#strDenpyoNumber").val();
	    var xstrNouhinbi = $("#dateNouhinbi").val();
	    var xdateNouhinbi = new Date(xstrNouhinbi);
	    var xDayList = ["日","月","火","水","木","金","土"];
	    if (xintResultCode == "<%=G_CON_RESULT_CODE_SUCCESSFUL %>") {
	        asHacchuKakuteiSearch(1);
            $("#lblstrHacchuMotoDenpyoNumber").text(xstrDenpyoNumber);
            $("#lblChangeNouhinbi").text(xstrNouhinbi + " (" + xDayList[xdateNouhinbi.getDay()] +")");
        } else {
            var xDate = new Date();
            $("#strWorkCreateDate").val(xDate.getFullYear() + "/" + xDate.getMonth() + "/" + xDate.getDate() +" " + xDate.getHours() + ":"+ xDate.getMinutes() + ":" + xDate.getSeconds());
        }
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
