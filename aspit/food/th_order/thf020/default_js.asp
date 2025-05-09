<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*  　　　　    : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止) by 藤本
'*              : Rev 17.6.1   No.17_029  Androidタブレット　Chrome最新版（57.0.2987.132）対応 by 力久
'*              : Rev 22.2.1   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************
	
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	'ソフトウェアキーボード使用のため、Edge対応版共通関数に変更(Rev15.05.21)
	Call csIncludeCommonJavascriptHtml()

    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        '■■■ﾀﾌﾞﾚｯﾄ・ｽﾏﾎ時■■■
%>	
	    <script src="../../common/javascript/ecl.js"></script>
<%      
        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then
            Call csHTMLiScrollScript(56, 56)
        Else
            Call csHTMLiScrollScript(42, 35)
        End If
    End If
%>
<script type="text/javascript">
<!--
history.forward();

csSetCommandWidth = function(){};

// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);

    <%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
          If Not afIsTransitionFromMenu() Then%>
            //戻るボタン表示(タブレット・スマホ)
            asShowBackButton()
        <%Else%>
            //戻るボタン非表示(タブレット・スマホ)
            asHideBackButton(1);
        <%End If %>
        
	    <%' ピンチイン/アウトの禁止'%>
	    document.documentElement.addEventListener('touchstart', function (event) {
	        if (event.touches.length > 1) {
	            event.preventDefault();
	        }
	    }, false);
	    
	    <%' ダブルタップの禁止'%>
	    var lastTouchEnd = 0;
	    document.documentElement.addEventListener('touchend', function (event) {
	        var now = (new Date()).getTime();
	        if (now - lastTouchEnd <= 500) {
	            event.preventDefault();
	        }
	        lastTouchEnd = now;
	    }, false);
    <%End If %>


    //タブレット・スマホトップボタン押下
	$("#divArrowBtnTop").click(function () {
        if ($("#hidIsExistInputData").val()==='True') {
	        //未更新データチェック
            if (!afIsIgnoreInputData('<%=MSG_COMF007%>')) {
                return false;
            }
        } else {
            if(!afAskEnd()){
                return false;
            }
        }

        var form = document.createElement("form");
        form.action = "<% = Application("Food_To_Portal") %>";
        form.method = 'post';
        $("body").append(form);
        form.submit();
	});

    //タブレット・スマホメニューボタン押下
	$("#divArrowBtnMenu").click(function () {
        if ($("#hidIsExistInputData").val()==='True') {
	        //未更新データチェック
            if (!afIsIgnoreInputData('<%=MSG_COMF007%>')) {
                return false;
            }
        } else {
            if(!afAskEnd()){
                return false;
            }
        }

        var form = document.createElement("form");
        form.action = "../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>";
        form.method = 'post';
        $("body").append(form);
        form.submit();
	});

    //タブレット・スマホ検索条件表示ボタン押下
	$("#divArrowBtnKensakuToggle").click(function () {
	    <%If afIsTransitionFromTHF100_Input() Then%>
        if ($("#hidKensakuMode").val() == 1){
            $(".HideSearchConditionNotPC").show();
            $("#divArrowBtnKensakuToggle").hide(); 
            $("#idSearch_Meisai").hide();
            $("#idOrderEnteredSearch_Meisai").hide();
            $("#divArrowBtnBack").show(); 
        }else{
	        $("#divKensaku").show()
            $("#tblKensaku").show()
            $("#divArrowBtnKensakuToggle").hide(); 
            $("#divArrowBtnBack").show(); 
        }
        <%Else%>
	        $("#divKensaku").show()
	        $("#tblKensaku").show()
	        $("#divArrowBtnKensakuToggle").hide(); 
	        <%If afIsTransitionFromTHF010 or afIsTransitionFromTHF100_Circle Then%>
	            $("#divArrowBtnBack").show(); 
	        <%End If%> 

        <%End If%>

	    $(window).scrollTop(0);
	});

    //タブレット・スマホ戻るボタン押下
	$("#divArrowBtnBack").click(function () {
        if(afAskEnd()){
	        <%If afIsTransitionFromTHF010 Then%>
            if (typeof(asTransition) == 'function') {
                        asTransition(<%=P_CON_SHORI_MODE_TRANSITION_THF010%>);
                    } else {
                        location.href='../thf010/default.asp';
            }
            <%Else%>
                if (typeof(asTransition) == 'function') {
                    asTransition(<%=P_CON_SHORI_MODE_TRANSITION_THF100%>);
                } else {
                    frmTransitionTHF100.submit();
            }
                    <%End If%>
        }
	});
});

<%
'************************************************************************
'*	JS関数名    : asShowBackButton
'*	機能概要    : 戻るボタン表示(タブレットスマホ)
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*  　　　　    : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
%>
function asShowBackButton() {
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then%>
        //トップボタン調整(タブレット)
        cfArrowBoxFill("canvasArrowBtnTop", 90, 48, 16, 4, "left");
        cfArrowBoxStroke("canvasArrowBtnTop", 90, 48, 16, 4, "left", "dimgray");

        //戻るボタン調整(タブレット)
        cfArrowBoxFill("canvasArrowBtnBack", 80, 48, 16, 4, "left");
        cfArrowBoxStroke("canvasArrowBtnBack", 80, 48, 16, 4, "left", "dimgray");

        //検索条件表示ボタン調整(タブレット)
        cfArrowBoxFill("canvasArrowBtnKensakuToggle", 110, 48, 16, 4, "left");
        cfArrowBoxStroke("canvasArrowBtnKensakuToggle", 110, 48, 16, 4, "left", "dimgray");
    <%Else%>
        //トップボタン調整(スマホ)
        cfArrowBoxFill("canvasArrowBtnTop", 70, 36, 9, 4, "left");
        cfArrowBoxStroke("canvasArrowBtnTop", 70, 36, 9, 4, "left", "dimgray");

        //戻るボタン調整(スマホ)
        cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
        cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");

        //検索条件表示ボタン調整(スマホ)
        cfArrowBoxFill("canvasArrowBtnKensakuToggle", 90, 36, 9, 4, "left");
        cfArrowBoxStroke("canvasArrowBtnKensakuToggle", 90, 36, 9, 4, "left", "dimgray");
    <%End If%>
    //戻るボタン表示(タブレットスマホ)
    <%If Not afIsTransitionFromTHF010 or Not afIsTransitionFromTHF100_Input or Not afIsTransitionFromTHF100_Circle Then%>
    $("#divArrowBtnBack").show();
    <%End If%>
    $("#divArrowBtnKensakuToggle").hide();

}

<%
'************************************************************************
'*	JS関数名    : asHideBackButton
'*	機能概要    : 戻るボタン非表示(タブレットスマホ)
'*	引数        : vMode 1:トップ、メニュー表示 2:トップ、メニューそのまま
'*	備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*  　　　　    : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
%>
function asHideBackButton(vMode) {
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then%>
    //トップボタン調整(タブレット)
       cfArrowBoxFill("canvasArrowBtnTop", 90, 48, 16, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnTop", 90, 48, 16, 4, "left", "dimgray");

    //戻るボタン調整(タブレット)
    cfArrowBoxFill("canvasArrowBtnBack", 80, 48, 16, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnBack", 80, 48, 16, 4, "left", "dimgray");

    //検索条件表示ボタン調整(タブレット)
    cfArrowBoxFill("canvasArrowBtnKensakuToggle", 105, 48, 16, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnKensakuToggle", 105, 48, 16, 4, "left", "dimgray");
    <%Else%>
    //トップボタン調整(スマホ)
        cfArrowBoxFill("canvasArrowBtnTop", 70, 36, 9, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnTop", 70, 36, 9, 4, "left", "dimgray");

    //戻るボタン調整(スマホ)
    cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");

    //検索条件表示ボタン調整(スマホ)
    cfArrowBoxFill("canvasArrowBtnKensakuToggle", 85, 36, 9, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnKensakuToggle", 85, 36, 9, 4, "left", "dimgray");
    <%End If%>
    
    if (vMode == 1){
        //トップ・メニュー表示
        $("#divArrowBtnTop").show();
        $("#divArrowBtnMenu").show();
    }

    <%If afIsTransitionFromTHF100_Input() Then%>
    if ($('#HideSearchConditionNotPC').is(':visible')) {
        $("#divArrowBtnKensakuToggle").hide();
    }else{
        $("#divArrowBtnKensakuToggle").show();
    }
    <%Else%>
    if ($('#tblKensaku').is(':visible')) {
        $("#divArrowBtnKensakuToggle").hide();
    }else{
        $("#divArrowBtnKensakuToggle").show();
    }

    <%End If%>

    //戻るボタン非表示(タブレットスマホ)
    if ($('#divArrowBtnKensakuToggle').is(':visible')) {
        $("#divArrowBtnBack").hide();
    }

}
// -->
</script>

<%
	'--------------------------------------------------
	' プログラム共通JS
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'クッキー値の設定・取得用
	Call csSetCookie()
	Call csGetCookie()
	
	'デバッグモード向け共通処理呼出
	Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
%>
function afShowLayer(vLayerId) {
    <%If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
	    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 50, document.body.scrollLeft + 30);
    <%Else%>
	    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop), 0);
    <%End If%>
}
<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
%>
function afShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idCommonMessageBlock").show();
    //レイアウト調整
	asAdjustLayout();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afShowErrorMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vId:Id名 vMessage : 指定メッセージ
'*  備考        : 
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afShowErrorMessage(vId, vMessage) {
    $("#" + vId).html(vMessage);
    $("#" + vId).addClass('BoldRed');
}

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
}
<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
%>
function asDebugShowMap(vMap) {
<% If apblnConst_DebugMode Then %>
	try{
		var xKey;
		var xMsg = "{\n  ";
		var xFlg = true;
		for (xKey in vMap) {
			if (xFlg) {
				xMsg += xKey + " : " + vMap[xKey]
				xFlg = false;
			} else {
				xMsg += "\n, " + xKey + " : " + vMap[xKey]
			}
		}
		xMsg += "\n}"
		alert(xMsg);
	} catch(e) {
	}
<% End If %>
}

<%
'************************************************************************
'*  JS関数名    : asConsoleLog
'*  機能概要    : F12開発者ツールのコンソールにログを出力する
'*  引数        : vObj   : メッセージ
'*              : vTitle : タイトル(任意)
'*  備考        : 無し
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
%>
function asConsoleLog(vObj, vTitle) {
    if (window.console) {
        if (window.console.log) {
            var xTime = "[" + (+new Date()) + "]";
            if (vTitle) {
                window.console.log(xTime, vTitle, vObj);
            } else {
                window.console.log(xTime, vObj);
            }
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asOnErrorParameterShortness
'*  機能概要    : パラメータ不足時の後処理
'*  引数        : vMessageBackToMenu  : メニューへ遷移時用メッセージ
'*              : vMessageWindowClose : ウィンドウ閉じる用メッセージ
'*  備考        : 無し
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
%>
function asOnErrorParameterShortness(vMessageBackToMenu, vMessageWindowClose) {
    if (cfEqDeviceType(G_CON_DEVICE_PC)) {
        $("#divKensaku, #divMeisai, #idSearchLayer, img.CommandButton").hide();
        if ("frmMenu" in window) {
            alert(vMessageBackToMenu);
            //メニューへ遷移
            frmMenu.submit();
        } else {
            alert(vMessageWindowClose);
            //ウィンドウ閉じる
            window.close();
        }
    } else {
        alert(vMessageBackToMenu);
        var form = document.createElement("form");
        form.action = "../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>";
        form.method = 'post';
        form.submit();
    }
}

//--------------------------------------------------
// 終了前メッセージ
//--------------------------------------------------
function afAskEnd(){
	<% csAskEnd apSpec.strTitleBrowser %>
	return true;
}

// -->
</script>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SEARCH
				Call asCreateJavascriptHtml_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
    Else
        If apblnSoftMeritUseFlg Then%>
        <!--ｿﾌﾒﾘ使用ｴﾗｰの際は戻るボタンは非表示-->
        <script type="text/javascript">
            $("#imgCmdOrderConditionSetting").show();
            $("#imgCmdOrderConditionSetting").click(function () {
                location.href = '../thf010/default.asp';
            });
        </script>
        <% Else %>
        <!--エラー時でも遷移ボタンは表示-->
        <script type="text/javascript">
            $("#imgCmdOrderConditionSetting").show();
            $("#imgCmdOrderStatusList").show();
            $("#imgCmdOrderConditionSetting").click(function () {
                location.href = '../thf010/default.asp';
            });
            $("#imgCmdOrderStatusList").click(function () {
                frmTransitionTHF100.submit();
            });
        </script>
        <%End If
    End If
	
End Sub
%>
