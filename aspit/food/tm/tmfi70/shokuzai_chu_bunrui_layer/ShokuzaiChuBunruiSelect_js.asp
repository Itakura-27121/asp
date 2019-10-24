<!-- ShokuzaiChuBunruiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : ShokuzaiChuBunruiSelect_js.asp
'*  機能概要        : 食材中分類セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************

Sub asIncludeShokuzaiChuBunruiSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShokuzaiChuBunruiSelectHeader_Param()
'*  機能概要    : 食材中分類セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 食材中分類セレクトボックスのID（例："idChuBunruiSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue       : 初期選択値
'*              : ・(ID名)_FlagNoSelect    : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_ValueType       : 値の持ち方（1:大分類CD4桁+中分類CD4桁、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect   : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdDaiBunrui     : 連動させる大分類セレクトボックスのID(例："idDaiBunruiSelector"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝1(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI)
'*              :   Value : 大分類CD4桁+中分類CD4桁
'*              :   Text  : 業態名称
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（セレクトボックスID）
Dim xId_SelectBox
	xId_SelectBox = cfNullToDefault(vstrSelectBoxId, "")
	If xId_SelectBox = "" Then
		Exit Sub
	End If

'■変数（hiddenのID）
Dim xId_InitValue
Dim xId_FlagNoSelect
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdDaiBunrui
	xId_InitValue       = xId_SelectBox & "_InitValue"
	xId_FlagNoSelect    = xId_SelectBox & "_FlagNoSelect"
	xId_ValueType       = xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect   = xId_SelectBox & "_IdKigyoSelect"
	xId_IdDaiBunrui     = xId_SelectBox & "_IdDaiBunrui"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdDaiBunrui
Dim xAg_InitFlag		'初期表示フラグ
Dim xAg_DisabledFlag	'不活性フラグ
Dim xAg_LoadFlag		'ロード中フラグ
	xAg_InitValue       = "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect    = "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_ValueType       = "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect   = "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdDaiBunrui     = "ag_" & xId_SelectBox & "_IdDaiBunrui"
	xAg_InitFlag        = "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag    = "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag        = "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue      %> = "0";
var <% = xAg_FlagNoSelect   %> = "1";
var <% = xAg_ValueType      %> = "<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>";
var <% = xAg_IdKigyoSelect  %> = "";
var <% = xAg_IdDaiBunrui    %> = "";
var <% = xAg_InitFlag       %> = true;
var <% = xAg_DisabledFlag   %> = false;
var <% = xAg_LoadFlag       %> = false;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue      %>").size() != 0) {<% = xAg_InitValue      %> = $("#<% = xId_InitValue      %>").val();}
		if ($("#<% = xId_FlagNoSelect   %>").size() != 0) {<% = xAg_FlagNoSelect   %> = $("#<% = xId_FlagNoSelect   %>").val();}
		if ($("#<% = xId_ValueType      %>").size() != 0) {<% = xAg_ValueType      %> = $("#<% = xId_ValueType      %>").val();}
		if ($("#<% = xId_IdKigyoSelect  %>").size() != 0) {<% = xAg_IdKigyoSelect  %> = $("#<% = xId_IdKigyoSelect  %>").val();}
		if ($("#<% = xId_IdDaiBunrui    %>").size() != 0) {<% = xAg_IdDaiBunrui    %> = $("#<% = xId_IdDaiBunrui    %>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>":
			break;
		default:
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
			<% End If %>
			return;
		}
	}
	
	<%
	' 親セレクトボックスとの連動を設定
	' ・大分類選択(シングルセレクト)が存在する場合 ⇒ 大分類選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・企業選択(シングルセレクト)が存在する場合   ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合                 ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
	var xblnCoupledFlag = false;
	if (<% = xAg_IdDaiBunrui %> != "" && cfIsSingleSelectBox(<% = xAg_IdDaiBunrui %>)) {
		$("#" + <% = xAg_IdDaiBunrui %>).change(function(){
		    cfLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
			});
		}
	} else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
		    cfLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
			});
		}
	} else {
		cfLoadSelect_<% = xId_SelectBox %>();
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
				cfLoadSelect_<% = xId_SelectBox %>();
			});
		}
	}
})
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfLoadSelect_<% = xId_SelectBox %>() {
	<%' セレクトボックスではない場合は処理を抜ける %>
	if (!cfIsSelectBox("<% = xId_SelectBox %>")) {
		<% If vblnDebugMode Then %>
		alert("デバッグモード警告：'<% = xId_SelectBox %>'がセレクトボックスでありません");
		<% End If %>
		return;
	}
	
	<%' ロード中の場合処理を抜ける %>
	if (<% = xAg_LoadFlag %>) { return; }
	<% = xAg_LoadFlag %> = true;
	
	<%' セレクトボックス無効化 %>
	<% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").attr("disabled");
	$("#<% = xId_SelectBox %>").attr("disabled", "disabled");
	
	<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） %>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	
	<%' 選択大分類CD取得（大分類選択(シングルセレクト)が存在する場合） %>
	var xSelDaiBunrui = "0";
	if (<% = xAg_IdDaiBunrui %> != "" && cfIsSingleSelectBox(<% = xAg_IdDaiBunrui %>)) {
		xSelDaiBunrui = $("#" + <% = xAg_IdDaiBunrui %>).val();
	}
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../tmfi70/shokuzai_chu_bunrui_layer/ShokuzaiChuBunruiSelect_ajax.asp"
		  , { strSelectId       : "<% = xId_SelectBox %>"
			, intMode           : agSelect_Common_Mode
			, lngLogonKigyoCd   : agSelect_Common_LogonKigyoCd
			, strLogonUserId    : agSelect_Common_LogonUserId
			, intTenpoKubun     : agSelect_Common_TenpoKubun
			, strKitenDay       : agSelect_Common_KitenDay
			, lngSelKigyoCd     : xSelKigyoCd
			, strDaiBunrui      : xSelDaiBunrui
			, intFlgNoSelect    : <% = xAg_FlagNoSelect %>
			, intValueType      : <% = xAg_ValueType %>
			, blnDebugMode      : "<% = vblnDebugMode %>"
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	if (status == "success") {
		<%' 初期ロードorリセット時の初期値取得 %>
		if (<% = xAg_InitFlag %>) {
			var xArray = <% = xAg_InitValue %>.split(",");
			var xNoSelect = true;
			for (xKey in xArray) {
				if (xArray[xKey].length > 4) {
					$(".opt_<% = xId_SelectBox %>[value='" + xArray[xKey] + "']").attr("selected", "selected");
					xNoSelect = false;
				}
			}
			if ($("#idOption0_<% = xId_SelectBox %>").attr("selected")) {
				$(".opt_<% = xId_SelectBox %>").removeAttr("selected");
				xNoSelect = true;
			}
			if (xNoSelect) {
				$("#idOption0_<% = xId_SelectBox %>").attr("selected", "selected");
			}
			$("#<% = xId_SelectBox %>").get(0).scrollTop = 0;
		}
		<%' セレクトボックス無効化解除 %>
		if (<% = xAg_DisabledFlag %> == false) {
			$("#<% = xId_SelectBox %>").removeAttr("disabled");
		}
		<%' セレクトボックス変更イベントの起動 %>
		$("#<% = xId_SelectBox %>").trigger("change");
		<%' 初期表示フラグを解除 %>
		<% = xAg_InitFlag %> = false;
	} else {
		<%' ajaxエラー %>
		<% If vblnDebugMode Then %>
		$(".divMain").html(text);
		<% End If %>
	}
	<% = xAg_LoadFlag %> = false;
}
//-->
</script>
<%
End Sub
%>
