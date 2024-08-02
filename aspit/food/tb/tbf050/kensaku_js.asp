<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.1.5 新規作成 by 西野
'*  　　　  　　　: Rev 15.9.1 店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*	              : Rev 17.8.17   No17-043 エラーデータ検索時の対象期間項目修正 by 松尾
'*                : Rev 24.7.25   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　  : Sub asKensakuJavaScript()
'*  機能概要　　  : 検索画面のJavaScript作成
'*  引数　　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　　: Rev 12.1.5 新規作成 by 西野
'*  　　　  　　　: Rev 15.9.1 店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*	              : Rev 17.8.17   No17-043 エラーデータ検索時における処理の修正 by 松尾
'*                : Rev 24.7.25   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
<script Language="JavaScript">
<!--

//検索画面の非表示、ｺﾏﾝﾄﾞﾎﾞﾀﾝの非表示
if (<%=apintPhase%> != 0){
	asSetKensakuDisplay(0);
}
//Waite画像の表示
if (<%=apintPhase%> == 1){
	asDisplayWait(1);
}

//ブラウザの戻るボタンを無効化
history.forward();
 
<%	Call csFuncIsNumeric %>     //数値チェック
<%	Call csFuncIsNumeric2 %>    //数値チェック
<%	Call csFuncChkDate %>     　//日付の妥当チェック

//=======================================================================
//  機能概要　　  : 初期表示 背景色をｾｯﾄ
//=======================================================================
var agint_InitGatsudoY         // 初期選択年(月度)
var agint_InitGatsudoM         // 初期選択月(月度)
var agint_InitDayY             // 初期選択年(日)：本日度
var agint_InitDayM             // 初期選択月(日)：本日度
var agint_InitDayD             // 初期選択日(日)：本日度
var apint_InitYDayY            // 初期選択年(日)：本日度-1日
var apint_InitYDayM            // 初期選択月(日)：本日度-1日
var apint_InitYDayD            // 初期選択日(日)：本日度-1日
var apmoment_YMDFrom           // 日付From　　　：本日度 - 3ヵ月

var agblnTaCommon_DateFromExist     // 日付開始セレクトの存在フラグ

$(function(){
   	
    //画面項目表示
    asSetItem();
	
    //年月日押下時の処理を起動
    asSetDate();

    //空白divの縦幅設定
    $('#divKensakuNull').height( $('#divKensakuList').height()+5 );
	
    //ｺﾏﾝﾄﾞﾎﾞﾀﾝの表示
    if (<%=apintPhase%> == 0){
        asDisplayCommand(1,0,0);
    }
	
    //部署ｾﾚｸﾄが変更された場合、部署管理単位を取得する
    var xErrShow;
    $("#idBushoSelector").change(function(){
        if ($("#idTenpoSelector").val() == "0") {
            // 店舗選択無し
            if (parseInt($("#idOnlyKigyoBusho").val()) == 1) {
                xErrShow = 1;
            } else {
                xErrShow = 0;
            }
        } else {
            if (parseInt($("#idBushoSelector_FlagManageBusho").val()) == 1) {
                xErrShow = 1;
            } else {
                xErrShow = 0;
            }
        }
        if (parseInt(xErrShow) == 1) {
	        $("#idKensakuBushoErr").show();
        } else {
	        $("#idKensakuBushoErr").hide();
	        // 応援先部署不明ｴﾗｰﾃﾞｰﾀが消えてしまうので検索条件を年月日に強制移動
	        if (parseInt(frmKensaku.hidrdoKensaku.value) == 4) {
	            $("#idKensakuYMD_Kikan_Label").hide();
	            $("#idKensakuYMD_To").hide();
	            frmKensaku.rdoKensaku.value=0;
	            frmKensaku.hidrdoKensaku.value=0;
	            frmKensaku.rdoKensaku[0].checked=true;
	            asSetItem();
	        }
        }
    });
    // moment.jsの言語設定
    moment.lang('ja', {
        weekdays: ["日曜日","月曜日","火曜日","水曜日","木曜日","金曜日","土曜日"],
        weekdaysShort: ["日","月","火","水","木","金","土"] });

    // 検索条件エラーデータ時の年月日From
    apmoment_YMDFrom = moment([agint_InitDayY, agint_InitDayM - 1, agint_InitDayD]);
    apmoment_YMDFrom.subtract(<%= P_CON_ERROR_DATA_GET_MONTH%>, 'months');
    $("#idKensakuYMD_From").text(apmoment_YMDFrom.format("YYYY年M月D日（ddd）") + "　～　");
})

//=======================================================================
//  機能概要　　  : 検索条件ﾗｼﾞｵﾎﾞﾀﾝ切替時
//=======================================================================
function asSetItem() {
	switch (parseInt(frmKensaku.hidrdoKensaku.value)) {

			case 0:
			    //勤怠データ・応援データの表示切替
				$("#idKintai").show();
				$("#idOuen").show();
			    // 年月の表示切替
				$("#idKensakuYMD_From").hide();
				$("#idKensakuYMD").show();
				$("#idKensakuYMD_Month label").html("月");
				$("#idKensakuYMD_Day").show();
				$("#idKensakuYMD_Kikan_Label").hide();
				$("#idKensakuYMD_To").hide();
			    // 従業員表示切替	
				$("#idSyainCd1").show();
				$("#idSyainCd3").show();
				$("#idSyainCd2").hide();
				afGetYoubi();
				break;
			case 1:
				//勤怠データ・応援データの表示切替
				$("#idKintai").hide();
				$("#idOuen").hide();
			    // 年月の表示切替
				$("#idKensakuYMD_From").hide();
				$("#idKensakuYMD").show();
				$("#idKensakuYMD_Month label").html("月度");
				$("#idKensakuYMD_Day").hide();
				$("#idKensakuYMD_Kikan_Label").hide();
				$("#idKensakuYMD_To").hide();
			    // 従業員表示切替
				$("#idSyainCd1").show();
				$("#idSyainCd3").show();
				$("#idSyainCd2").hide();
				break;
			case 2:
				//勤怠データ・応援データの表示切替
				$("#idKintai").hide();
				$("#idOuen").hide();
			    // 年月の表示切替
				$("#idKensakuYMD_From").hide();
				$("#idKensakuYMD").hide();
				$("#idKensakuYMD_Day").hide();
				$("#idKensakuYMD_Kikan_Label").hide();
				$("#idKensakuYMD_To").hide();
			    // 従業員表示切替
				$("#idSyainCd1").hide();
				$("#idSyainCd3").hide();
				$("#idSyainCd2").show();
				break;
	    case 3:
				//勤怠データ・応援データの表示切替
				$("#idKintai").hide();
				$("#idOuen").hide();
	        // 年月の表示切替
				$("#idKensakuYMD_From").show();
				$("#idKensakuYMD").hide();
				$("#idKensakuYMD_To").show();
			    // 従業員表示切替
				$("#idSyainCd1").hide();
				$("#idSyainCd3").hide();
				$("#idSyainCd2").show();
				break;
	        case 4:
	            //勤怠データ・応援データの表示切替
	            $("#idKintai").hide();
	            $("#idOuen").hide();
	            // 年月の表示切替
	            $("#idKensakuYMD_From").hide();
	            $("#idKensakuYMD").show();
	            $("#idKensakuYMD_Month label").html("月");
	            $("#idKensakuYMD_Day").show();
	            $("#idKensakuYMD_Kikan_Label").show();
	            $("#idKensakuYMD_To").show();
	            // 従業員表示切替
	            $("#idSyainCd1").hide();
	            $("#idSyainCd3").hide();
	            $("#idSyainCd2").show();
	            break;
	}
}

//=======================================================================
//  機能概要　　  : 検索条件ﾗｼﾞｵﾎﾞﾀﾝ切替時
//=======================================================================
function afSetInitDate() {

		switch (parseInt(frmKensaku.hidrdoKensaku.value)) {
			case 0:
			    // 年月日の初期値をセット
				$("#idKensakuY").val(agint_InitDayY);
				$("#idKensakuM").val(agint_InitDayM);
				$("#idKensakuD").val(agint_InitDayD);
				break;
			case 1:
			    // 年月の初期値をセット
				$("#idKensakuY").val(agint_InitGatsudoY);
				$("#idKensakuM").val(agint_InitGatsudoM);
				break;
			case 3:
			    // 年月日の初期値をセット
			    $("#idKensakuY").val(apmoment_YMDFrom.format("YYYY"));
			    $("#idKensakuM").val(apmoment_YMDFrom.format("MM"));
			    $("#idKensakuD").val(apmoment_YMDFrom.format("DD"));
			    $("#idKensakuY_To").val(apint_InitYDayY);
			    $("#idKensakuM_To").val(apint_InitYDayM);
			    $("#idKensakuD_To").val(apint_InitYDayD);
				break;
		    case 4:
		        // 年月日の初期値をセット
		        $("#idKensakuY").val(agint_InitDayY);
		        $("#idKensakuM").val(agint_InitDayM);
		        $("#idKensakuD").val(agint_InitDayD);
		        $("#idKensakuY_To").val(agint_InitDayY);
		        $("#idKensakuM_To").val(agint_InitDayM);
		        $("#idKensakuD_To").val(agint_InitDayD);
		        break;
		}
}

//=======================================================================
//  機能概要　　  : 曜日取得
//=======================================================================
function afGetYoubi() {
	<% csGetDayname "document.frmKensaku.selKensakuY", _
					"document.frmKensaku.selKensakuM", _
					"document.frmKensaku.selKensakuD","idYoubi" %>
                    }
function afGetYoubi_To() {
    <% csGetDayname "document.frmKensaku.selKensakuY_To", _
        "document.frmKensaku.selKensakuM_To", _
        "document.frmKensaku.selKensakuD_To","idYoubi_To" %>
    }

//=======================================================================
//  機能概要　　  : 年月日設定
//=======================================================================
function asSetDate() 
{
    if((frmKensaku.hidrdoKensaku.value==0)||(frmKensaku.hidrdoKensaku.value==3)||(frmKensaku.hidrdoKensaku.value==4)){
        //検索条件
        frmKensaku.hidKensakuYMD.value=frmKensaku.selKensakuY.value + '/' + frmKensaku.selKensakuM.value + '/' + frmKensaku.selKensakuD.value;
        afGetYoubi();
        //従業員検索ﾚｲﾔへの項目		
        frmKensaku.hidJyugyoinDefaultYear.value=frmKensaku.selKensakuY.value;
        frmKensaku.hidJyugyoinDefaultMonth.value=frmKensaku.selKensakuM.value;
        frmKensaku.hidJyugyoinDefaultDay.value=frmKensaku.selKensakuD.value;
        if((frmKensaku.hidrdoKensaku.value==3)||(frmKensaku.hidrdoKensaku.value==4)){
            frmKensaku.hidKensakuYMD_To.value=frmKensaku.selKensakuY_To.value + '/' + frmKensaku.selKensakuM_To.value + '/' + frmKensaku.selKensakuD_To.value;
            afGetYoubi_To();
        }
    
    }else if(frmKensaku.hidrdoKensaku.value==1){
		//検索条件
		frmKensaku.hidKensakuYMD.value=frmKensaku.selKensakuY.value + '/' + frmKensaku.selKensakuM.value;
		//従業員検索ﾚｲﾔへの項目		
		frmKensaku.hidJyugyoinDefaultYear.value=frmKensaku.selKensakuY.value;
		frmKensaku.hidJyugyoinDefaultMonth.value=frmKensaku.selKensakuM.value;
		frmKensaku.hidJyugyoinDefaultDay.value="01";
	}
}

//=======================================================================
//  機能概要　　  : 入力ﾘｾｯﾄ(検索条件ﾗｼﾞｵﾎﾞﾀﾝ押下ｲﾍﾞﾝﾄ発生)
//=======================================================================
function asReset() {
	
	//$("*[name=rdoKensaku]:checked").trigger("click");
	$("#lblSyainNm").html("");

}

//=======================================================================
//  機能概要　　  : 検索実行前ﾁｪｯｸ
//=======================================================================
function afKensaku()
{
var xDate
	
	asSetKensakuDisplay(1);
	asSetDate();

	//明細クリア
	$("#divMeisai_meisai").html('');
	switch (Number(frmKensaku.hidrdoKensaku.value)){
	//検索条件：年月日
	case 0:
		if (!csFuncChkDate(frmKensaku.selKensakuY, frmKensaku.selKensakuM, frmKensaku.selKensakuD)){
			frmKensaku.selKensakuY.focus();
			return false;}
		xDate = frmKensaku.selKensakuY.value + '/' + frmKensaku.selKensakuM.value + '/' + frmKensaku.selKensakuD.value;
		if (frmKensaku.hidDate.value<xDate){
			alert("未来データの入力できません。");
			frmKensaku.selKensakuY.focus();
			return false;}
		break;
	//検索条件：従業員
	case 1:
		if (frmKensaku.txtSyainCd.value==""){
			alert(cfReplaceMessage(MSG_ERR001_1, "従業員コード"));
			frmKensaku.txtSyainCd.focus();
			return false;}
		break;
	//検索条件：エラーデータ
	case 3:
		if (!csFuncChkDate(frmKensaku.selKensakuY_To, frmKensaku.selKensakuM_To, frmKensaku.selKensakuD_To)){
			frmKensaku.selKensakuY_To.focus();
			return false;}
		xDate = frmKensaku.selKensakuY_To.value + '/' + frmKensaku.selKensakuM_To.value + '/' + frmKensaku.selKensakuD_To.value;
		if (frmKensaku.hidDate.value<xDate){
			alert("未来データの入力できません。");
			frmKensaku.selKensakuY_To.focus();
			return false;}
		if (apmoment_YMDFrom.format("YYYY/MM/DD")>xDate){
		    alert("対象期間が正しくありません。");
		    frmKensaku.selKensakuY_To.focus();
		    return false;}
		break;
	//検索条件：応援先部署不明エラーデータ
	case 4:
	    if (!csFuncChkDate(frmKensaku.selKensakuY, frmKensaku.selKensakuM, frmKensaku.selKensakuD)){
	        frmKensaku.selKensakuY.focus();
	        return false;}
	    if (!csFuncChkDate(frmKensaku.selKensakuY_To, frmKensaku.selKensakuM_To, frmKensaku.selKensakuD_To)){
	        frmKensaku.selKensakuY_To.focus();
	        return false;}
	    xDate = frmKensaku.selKensakuY.value + '/' + frmKensaku.selKensakuM.value + '/' + frmKensaku.selKensakuD.value;
	    if (frmKensaku.hidDate.value<xDate){
	        alert("未来データの入力できません。");
	        frmKensaku.selKensakuY.focus();
	        return false;}
	    xDate = frmKensaku.selKensakuY_To.value + '/' + frmKensaku.selKensakuM_To.value + '/' + frmKensaku.selKensakuD_To.value;
	    if (frmKensaku.hidDate.value<xDate){
	        alert("未来データの入力できません。");
	        frmKensaku.selKensakuY.focus();
	        return false;}
	    //大小チェック
	    if (!cfValidateDateCompare_ById("idKensakuY","idKensakuM","idKensakuD","idKensakuY_To","idKensakuM_To","idKensakuD_To")) {
	        return false;
	    }	
	    break;
	default:
	}
	
	//社員CD入力チェック
	if (frmKensaku.txtSyainCd.value!=""){
		if (csFuncIsNumeric(frmKensaku.txtSyainCd)==false){
			frmKensaku.txtSyainCd.focus();
			return false;}
		if (csFuncIsNumeric2(frmKensaku.txtSyainCd,8,0)==false){
			frmKensaku.txtSyainCd.focus();
			return false;}}
		if (frmKensaku.txtSyainCd.value < 0){
			alert(MSG_ERR004);
			frmKensaku.txtSyainCd.focus();
			return false;}
	
	//部署選択時、店舗選択が必須
	if (frmKensaku.selBusho.value!="0"){
		if (frmKensaku.selTenpo.value=="0"){
			alert("部署選択時は店舗選択が必須になります。");
			frmKensaku.selTenpo.focus();
			return false;}}

	//検索条件：従業員選択以外の時、店舗未選択時に警告を出す
	if (Number(frmKensaku.hidrdoKensaku.value) != 1 && frmKensaku.selTenpo.value=="0"){
		if (confirm("店舗が選択されていません。宜しいでしょうか？")==false){
			frmKensaku.selTenpo.focus();
			return false;}}

	frmKensaku.submit();

}

//=======================================================================
//  機能概要　　  : 店舗確認ﾚｲﾔ表示処理
//=======================================================================
function afTenpoCheck(){
	if (<%=apintPhase%>==0){
		asSetKensakuDisplay(1);
	}
		
	$("#divTenpoCheck").html("");
    
	var xDataMap = {
	     ShoriMode		: 0
		,KigyoCd        : $("#idKigyoSelector").val()
	}

	csAspitLoad({
	     selector   : "#divTenpoCheck"
        ,name       : "afTenpoCheck"
        ,url        : "../tbf050/tenpocheck.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) {
            // 通信成功
            cfOpenPopup("divTenpoCheck");
	    }
        ,error      : function(responseText, textStatus, jqXHR) {
        }
    });
}



//=======================================================================
//  機能概要　　  : ｺﾏﾝﾄﾞﾎﾞﾀﾝの表示
//=======================================================================
function asDisplayCommand(vFlg,vUpdFlg,vWaitFlg){
//vFlg    :表示 非表示切換
//vUpdFlg :更新ﾎﾞﾀﾝ、強制更新ﾎﾞﾀﾝの表示切替対象
//vWaitFlg:AjaxのWait画像の表示切替対象
var apintTenpoDispFlg = <%=apintTenpoDispFlg%>
	
	if (vFlg==0){
	//非表示
		$("#imgSearch").hide();
		if (apintTenpoDispFlg==1){
		$("#imgTenpoCheck").hide();
		}
		if (vUpdFlg==1){
			$("#imgUpdate").hide();
			$("#imgAllUpdate").hide();
		}
		if (vWaitFlg==1){
			$("#Ajax_divWait").show();
		}

	}else{
	//表示
		$("#imgSearch").show();
		if (apintTenpoDispFlg==1){
		$("#imgTenpoCheck").show();
		}
		if (vUpdFlg==1){
			$("#imgUpdate").show();
			$("#imgAllUpdate").show();
		}
		if (vWaitFlg==1){
			$("#Ajax_divWait").hide();
		}
	}
	
}

//=======================================================================
//  機能概要　　  : Wait画像の表示
//=======================================================================
function asDisplayWait(vFlg){
	
	if (vFlg==1){
		//表示
		$("#Ajax_divWait").show();
	}else{
	    //非表示
		$("#Ajax_divWait").hide();
	}
}

//=======================================================================
//  機能概要　　  : 検索実行時のｺﾏﾝﾄﾞ制御
//=======================================================================
function asCommandKensaku(){
    
    //ｺﾏﾝﾄﾞﾎﾞﾀﾝ非表示
	asDisplayCommand(0,1,0);
	
	//検索実行処理
	if(afKensaku()==false){
		asDisplayCommand(1,0,1);
	}else{
		asDisplayWait(1);
	}

}

//=======================================================================
//  機能概要　　  : 更新実行時のｺﾏﾝﾄﾞ制御
//=======================================================================
function asCommandUpdate(vFlg){
    
    //ｺﾏﾝﾄﾞﾎﾞﾀﾝ非表示
	asDisplayCommand(0,1,0);
	$(".PopupBackgroundWrapper").show();

	//更新処理
	if(afCheck(vFlg)==false){
		asDisplayCommand(1,1,1);
		//背景色変更
		$(".PopupBackgroundWrapper").hide();
	}else{
		//Waite画像表示
		var jTop = ($("body").height() - $("#divUpdateWait").height()) / 2;
		var jHeight = ($("body").width() - $("#divUpdateWait").width()) / 2;
		cfOpenPopup("divUpdateWait",jTop,jHeight);
	}

}

//=======================================================================
//  機能概要　　  : 戻るボタン押下時処理
//=======================================================================
function asjBackToPreUrl() {
	frmBackToPrePage.submit();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.9.1  新規作成 by 江崎
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.9.1  新規作成 by 江崎
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#Ajax_divWait").hide();
}
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});
//-->
</script>
<%
End Sub
%>