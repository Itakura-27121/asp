<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kanrikubun/KanriKubunSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kanrikubun/KanriKubunSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="command.asp"-->
<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="title.asp"-->
<!--#INCLUDE FILE="title_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面表示
'*  備考        :
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*              : Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*              : Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.6  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 西野
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No12 by 吉村
'************************************************************************
%>

<%

	'メイン
	Call asMain


Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'エラーCD初期化
	aplngErrorCd = 0
	'画面遷移ﾌﾗｸﾞ初期化
	apblnBackFlag_tar94 = False

    If CStr(Request("sessID")) <> "" Then
        'FL管理表
        apblnBackFlag_tar94 = True
    End If

    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
	Else
		'検索データ取得
		Call afGetKensakuData()

		'DB接続解除
		Call cfCloseDatabase
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
'デバッグモード向け共通処理呼出
Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript" src="../../te/common/shift_pattern/ShiftPatternData.js?20141027185900"></script>
<script type="text/javascript">
<!--
    history.forward();

    // Ajaxエンコーディング用Javascriptの読み込み
    $(function() {
        var script_tag = document.createElement("script");
        script_tag.type = "text/javascript";
        script_tag.src = "../../../food/common_t/js_ajax_escape.js";
        $("body").append(script_tag);
    });
// -->
</script>

<%'* 共通SelectBoxのJavaScript *
If apintMode = G_CON_FC_MODE_SEE Then
    Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
End If

If Cstr(SESSION("wk_ComType")) = CON_HONBU Then
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
End If

Call csIncludeBushoSelectHeader_Param("idBushoSelector", apblnConst_DebugMode)
Call csIncludeKanriKubunSelectHeader_Param("idKanriKubunSelector", apblnConst_DebugMode)
Call csIncludeKanriKubunSelectHeader_Param("idKanriKubunSelector2", apblnConst_DebugMode)
Call csIncludeKanriKubunSelectHeader_Param("idKanriKubunSelector3", apblnConst_DebugMode)
'* 共通検索レイヤーのJavaScript *
Call csIncludeJugyoinSearchHeader_Param(False, apblnConst_DebugMode, True, True)

'* 個別のJavaScript *
Call asJavaScript_Common()
Call asJavaScript_Title()
Call asJavaScript_Command()
If aplngErrorCd = 0 Then
	Call asJavaScript_Kensaku()
End If


%>
<!-- 共通CSS -->
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<!--個別CSS-->
<link rel="StyleSheet" type="text/css" href="../tef060/tef060.css?Rev=21.11.30">
<title><%= P_CON_TITLE %></title>
</head>

<body>

<div id="idDivMain">

<div class="divHeader">

	<div class="divCommand">
		<%Call asMakeHtml_Command()%>
	</div>

	<div class="divTitle" style="width:820px;">
		<%Call asMakeHtml_Title()%>
	</div>
	
</div>
<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<div class="divMain" id="divKensakuMeisai">
<%If aplngErrorCd <> 0 Then
	'--エラー画面-----

	Call asMakeHtml_Error(aplngErrorCd)%>

<%Else
	'--エラー無し-----%>

	<%'検索部%>
	<div id="divKensaku" style="width:820px; margin-bottom:10px;">
		<%Call asMakeHtml_Kenaku()%>		
	</div>
	<%'明細部%>
	<div id="divMeisai"  style="width:100%;"></div>

	<%'○○休憩最大回数チェックAjax用○○%>
	<div id="divRestMaxCheck" class="nodisp"></div>

<%	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
	'Androidの場合%>
	<%'☆検索画面空白用☆%>
	<div id="divKensakuNull" class="nodisp"></div>
	<%'☆集計テーブル画面空白用☆%>
	<div id="divShukeiTblNull" class="nodisp"></div>
<%	End If%>

<%End If%>
</div>

</div>

	<%'○○シフト時間設定○○%>
	<div id="divShiftSet" class="PopupWrapper"></div>

	<%'○○従業員追加・入替○○%>
	<div id="divShainAdd" class="PopupWrapper"></div>

	<%'○○時間設定色の説明 ○○%>
	<div id="divColorDescription" class="PopupWrapper"></div>

	<%'○○メール送信設定○○%>
	<div id="divMailSend" class="PopupWrapper"></div>

<%
'検索待機中画像
Call csCommonAjaxWaitHtml()
'共通DIV
Call csCommonDivHtml()
'店舗検索レイヤー
Call csCreateTenpoSearchLayerHtml_Param(False)
'従業員検索レイヤー
Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)    
%>

</body>
</html>
<%
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
End Sub
%>
