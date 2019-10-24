<!-- Shiiresaki_thf020_Select_js.asp -->
<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf020_Select_js.asp
'*  機能概要        : 仕入先セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.12.26 新規作成 by 田坂
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 16.5.11  No.16_007 ホンダ開発 「(ID名)_DataType」の追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「(ID名)_IdShiiresakiGroupSelect」の追加 by 吉村
'************************************************************************

Sub csIncludeShiiresaki_thf020_SelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresaki_thf020_SelectHeader_Param()
'*  機能概要    : 仕入先セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 仕入先セレクトボックスのID（例："idShiiresaki_thf020_Selector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue                 : 初期選択値
'*              : ・(ID名)_FlagNoSelect              : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_DataType                  : 値の持ち方（1:仕入先のみ、2:配送店舗のみ、9:全て(※既定値)）
'*              : ・(ID名)_IdKigyoSelect             : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect             : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_IdShiiresakiGroupSelect   : 連動させる発注用仕入先グループセレクトボックスのID(例："lngHacchuShiiresakiGroup"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected          : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_TenpoCD                   : 店舗CD
'*              : ・(ID名)_Kijunbi                   : 基準日
'*              : ・(ID名)_WorkCreateDateTime_THF100 : 発注状況一覧から遷移時の発注状況一覧のワーク作成日時(THF020のみで使用)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vDataType＝1(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI)
'*              :   Value : [M_店舗仕入先選択].[仕入先CD] + 100000000
'*              :   Text  : [M_企業仕入先].[仕入先略称]
'*              : ・vDataType＝2(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU)
'*              :   Value : [M_店舗].[店舗CD] + 200000000
'*              :   Text  : '(配送)'+[M_店舗].[店舗名称]
'*              : ・vDataType＝9(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL)
'*              :   G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI と G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOUの両方
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 16.5.11  No.16_007 ホンダ開発 無効なオプションの廃止と「(ID名)_DataType」の追加 by 吉村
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
Dim xId_DataType
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_IdShiiresakiGroupSelect
Dim xId_FlagKeepSelected
Dim xId_TenpoCD
Dim xId_Kijunbi
Dim xId_WorkCreateDateTime_THF100

	xId_InitValue				  = xId_SelectBox & "_InitValue"
	xId_FlagNoSelect			  = xId_SelectBox & "_FlagNoSelect"
	xId_DataType				  = xId_SelectBox & "_DataType"
	xId_IdKigyoSelect			  = xId_SelectBox & "_IdKigyoSelect"
	xId_IdTenpoSelect			  = xId_SelectBox & "_IdTenpoSelect"
	xId_IdShiiresakiGroupSelect	  = xId_SelectBox & "_IdShiiresakiGroupSelect"
	xId_FlagKeepSelected		  = xId_SelectBox & "_FlagKeepSelected"

    xId_TenpoCD	                  = xId_SelectBox & "_TenpoCD"
    xId_Kijunbi	                  = xId_SelectBox & "_Kijunbi"
    xId_WorkCreateDateTime_THF100 = xId_SelectBox & "_WorkCreateDateTime_THF100"


'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_DataType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_IdShiiresakiGroupSelect
Dim xAg_FlagKeepSelected

Dim xAg_TenpoCD
Dim xAg_Kijunbi
Dim xAg_WorkCreateDateTime_THF100

Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'固定false
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ

	xAg_InitValue				  = "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect			  = "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_DataType				  = "ag_" & xId_SelectBox & "_DataType"
	xAg_IdKigyoSelect			  = "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdTenpoSelect			  = "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_IdShiiresakiGroupSelect	  = "ag_" & xId_SelectBox & "_IdShiiresakiGroupSelect"
	xAg_IsValueUnique			  = "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_FlagKeepSelected		  = "ag_" & xId_SelectBox & "_FlagKeepSelected"

	xAg_TenpoCD             	  = "ag_" & xId_SelectBox & "_TenpoCD"
	xAg_Kijunbi             	  = "ag_" & xId_SelectBox & "_Kijunbi"
	xAg_WorkCreateDateTime_THF100 = "ag_" & xId_SelectBox & "_WorkCreateDateTime_THF100"


	xAg_SetValue				= "ag_" & xId_SelectBox & "_SetValue"
	xAg_InitFlag				= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag			= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag				= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue				  %> = "0";
var <% = xAg_FlagNoSelect			  %> = "1";
var <% = xAg_DataType				  %> = "<% = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL %>";
var <% = xAg_IdKigyoSelect			  %> = "";
var <% = xAg_IdTenpoSelect			  %> = "";
var <% = xAg_IdShiiresakiGroupSelect  %> = "";
var <% = xAg_FlagKeepSelected		  %> = "0";

var <% = xAg_TenpoCD             	  %> = "0";
var <% = xAg_Kijunbi             	  %> = "";
var <% = xAg_WorkCreateDateTime_THF100%> = "";

var <% = xAg_SetValue				  %> = "0";
var <% = xAg_IsValueUnique			  %> = false;
var <% = xAg_InitFlag				  %> = true;
var <% = xAg_DisabledFlag			  %> = false;
var <% = xAg_LoadFlag				  %> = false;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue				  %>").size() != 0) {<% = xAg_InitValue				   %> = $("#<% = xId_InitValue				  %>").val();}
		if ($("#<% = xId_FlagNoSelect			  %>").size() != 0) {<% = xAg_FlagNoSelect			   %> = $("#<% = xId_FlagNoSelect			  %>").val();}
		if ($("#<% = xId_DataType				  %>").size() != 0) {<% = xAg_DataType				   %> = $("#<% = xId_DataType				  %>").val();}
		if ($("#<% = xId_IdKigyoSelect			  %>").size() != 0) {<% = xAg_IdKigyoSelect			   %> = $("#<% = xId_IdKigyoSelect			  %>").val();}
		if ($("#<% = xId_IdShiiresakiGroupSelect  %>").size() != 0) {<% = xAg_IdShiiresakiGroupSelect  %> = $("#<% = xId_IdShiiresakiGroupSelect  %>").val();}
		if ($("#<% = xId_IdTenpoSelect			  %>").size() != 0) {<% = xAg_IdTenpoSelect			   %> = $("#<% = xId_IdTenpoSelect			  %>").val();}
		if ($("#<% = xId_FlagKeepSelected		  %>").size() != 0) {<% = xAg_FlagKeepSelected		   %> = $("#<% = xId_FlagKeepSelected		  %>").val();}

		if ($("#<% = xId_TenpoCD               	  %>").size() != 0) {<% = xAg_TenpoCD             	   %> = $("#<% = xId_TenpoCD               	  %>").val();}
		if ($("#<% = xId_Kijunbi               	  %>").size() != 0) {<% = xAg_Kijunbi             	   %> = $("#<% = xId_Kijunbi               	  %>").val();}
		if ($("#<% = xId_WorkCreateDateTime_THF100%>").size() != 0) {<% = xAg_WorkCreateDateTime_THF100%> = $("#<% = xId_WorkCreateDateTime_THF100%>").val();}

		<% = xAg_SetValue %> = <% = xAg_InitValue %>;
	}
	
	<%
	' 親セレクトボックスとの連動を設定
	' ・発注用仕入先グループ選択(シングルセレクト)が存在する場合 ⇒ 発注用仕入先グループ選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
	if (<% = xAg_IdShiiresakiGroupSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdShiiresakiGroupSelect %>)) {
		$("#" + <% = xAg_IdShiiresakiGroupSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			cfLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
			});
		}
	} else if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		$("#" + <% = xAg_IdTenpoSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			cfLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
			});
		}
	} else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			cfLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
			});
		}
	} else {
		cfLoadSelect_<% = xId_SelectBox %>();
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
				cfLoadSelect_<% = xId_SelectBox %>();
			});
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'************************************************************************
%>
function cfLoadSelect_<% = xId_SelectBox %>() {
	<%' セレクトボックスではない場合は処理を抜ける '%>
	if (!cfIsSelectBox("<% = xId_SelectBox %>")) {
		<% If vblnDebugMode Then %>
		alert("デバッグモード警告：'<% = xId_SelectBox %>'がセレクトボックスでありません");
		<% End If %>
		return;
	}
	
	<%' ロード中の場合処理を抜ける '%>
	if (<% = xAg_LoadFlag %>) { return; }
	<% = xAg_LoadFlag %> = true;
	
	<%' セレクトボックス無効化 '%>
	<% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
	$("#<% = xId_SelectBox %>").prop("disabled", true);
	
	<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	
	<%' 選択店舗Index取得（店舗選択(シングルセレクト)が存在する場合） '%>
	var xSelTenpo = "0";
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	
	<%' 選択発注用仕入先グループCD取得（発注用仕入先グループ選択(シングルセレクト)が存在する場合） '%>
	var xSelShiiresakiGroup = "0";
	if (<% = xAg_IdShiiresakiGroupSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdShiiresakiGroupSelect %>)) {
		xSelShiiresakiGroup = $("#" + <% = xAg_IdShiiresakiGroupSelect %>).val();
	}
	
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_ajax.asp"
		  , { strSelectId				   : "<% = xId_SelectBox %>"
			, intMode					   : agSelect_Common_Mode
			, lngLogonKigyoCd			   : agSelect_Common_LogonKigyoCd
			, strLogonUserId			   : agSelect_Common_LogonUserId
			, intTenpoKubun				   : agSelect_Common_TenpoKubun
			, strKitenDay				   : agSelect_Common_KitenDay
			, lngSelKigyoCd				   : xSelKigyoCd
			, strSelTenpoIndex			   : xSelTenpo
			, lngShiiresakiGroup		   : xSelShiiresakiGroup
			, intFlgNoSelect			   : <% = xAg_FlagNoSelect %>
			, intDataType				   : <% = xAg_DataType %>
			, blnDebugMode				   : "<% = vblnDebugMode %>"
			, intDefaultDBConnection	   : "<% = agintDefaultDBConnection %>"
			, intTenpoCD            	   : <% = xAg_TenpoCD %>
			, strKijunbi            	   : <% = xAg_Kijunbi %>
			, strWorkCreateDateTime_THF100 : <% = xAg_WorkCreateDateTime_THF100 %>
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う'
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
