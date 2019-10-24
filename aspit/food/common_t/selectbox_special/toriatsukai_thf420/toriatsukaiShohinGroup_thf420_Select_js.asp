<!-- toriatsukaiShohinGroup_thf420_Select_js.asp -->
<%
'************************************************************************
'*  モジュール名    : toriatsukaiShohinGroup_thf420_Select_js.asp
'*  機能概要        : 取扱商品グループセレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.12.25 新規作成 by 田坂
'************************************************************************

Sub csIncludeToriatsukaiShohinGroup_thf420_SelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeToriatsukaiShohinGroup_thf420_SelectHeader_Param()
'*  機能概要    : 取扱商品グループセレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 取扱商品グループセレクトボックスのID（例："idToriatsukaiShohinGroup_thf420_Selector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue              : 初期選択値
'*              : ・(ID名)_FlagNoSelect           : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_ValueType              : 値の持ち方（0:取扱商品グループCD、1:仕入先CD8桁 + 物流センターCD4桁 + 取扱商品グループCD4桁、その他:エラー）
'*              : ・(ID名)_IdButsuryuCenterSelect : 連動させる物流センターセレクトボックスのID(例："idButsuryuCenterSelector"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE)
'*              :   Value : M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD
'*              :   Text  : M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称
'*              : ・vintValueType＝1(G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCD_SHIWAKEGROUPCD)
'*              :   Value : M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD8桁(0埋め) + M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD4桁(0埋め) + M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD4桁(0埋め)
'*              :   Text  : M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称
'*  更新履歴    : Rev 15.12.25 新規作成 by 田坂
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
Dim xId_IdButsuryuCenterSelect

	xId_InitValue				  = xId_SelectBox & "_InitValue"
	xId_FlagNoSelect			  = xId_SelectBox & "_FlagNoSelect"
	xId_ValueType				  = xId_SelectBox & "_ValueType"
	xId_IdButsuryuCenterSelect	  = xId_SelectBox & "_IdButsuryuCenterSelect"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdButsuryuCenterSelect

Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ

	xAg_InitValue				= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect			= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_ValueType				= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IsValueUnique			= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_IdButsuryuCenterSelect	= "ag_" & xId_SelectBox & "_IdButsuryuCenterSelect"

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
var <% = xAg_ValueType				  %> = "<% = G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdButsuryuCenterSelect	  %> = "";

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
		if ($("#<% = xId_ValueType				  %>").size() != 0) {<% = xAg_ValueType				   %> = $("#<% = xId_ValueType				  %>").val();}
		if ($("#<% = xId_IdButsuryuCenterSelect	  %>").size() != 0) {<% = xAg_IdButsuryuCenterSelect   %> = $("#<% = xId_IdButsuryuCenterSelect	  %>").val();}

		switch (<% = xAg_ValueType %>) {
		    case "<% = G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE %>":
		        <% = xAg_IsValueUnique %> = true;
		        break;
		    case "<% = G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCD_SHIWAKEGROUPCD %>":
		        <% = xAg_IsValueUnique %> = true;
		        break;
		    default:
		        <% If vblnDebugMode Then %>
                alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
		        <% End If %>
			return;
		}
		<% = xAg_SetValue %> = <% = xAg_InitValue %>;
	}
	
	<%
	' 親セレクトボックスとの連動を設定
	' ・物流センターセレクトが存在する場合   ⇒ 物流センター選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合           ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>

    if (<% = xAg_IdButsuryuCenterSelect %> != "") {
	    $("#" + <% = xAg_IdButsuryuCenterSelect %>).change(function(){
	        <% = xAg_InitFlag %> = true;
	        cfLoadSelect_<% = xId_SelectBox %>();
	    });
		
	    if (agSelect_Common_FormId != "") {
	        $("#" + agSelect_Common_FormId).bind("reset", function() {
	            <% = xAg_InitFlag %> = true;
	            <% = xAg_SetValue %> = <% = xAg_InitValue %>;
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
'*  更新履歴    : Rev 15.12.25 新規作成 by 田坂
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
	
	<%' 選択店舗Index取得（店舗選択(シングルセレクト)が存在する場合） '%>
	var xSelTenpo = "0";

    <%' 選択物流センターCD取得（物流センター選択が存在する場合） '%>
    var xButsuryuCenterCdCsv = "0";
    if (cfIsSingleFormItem(<% = xAg_IdButsuryuCenterSelect %>)) {
        <%'シングルセレクトの場合、選択されている値を取得'%>
        xButsuryuCenterCdCsv = $("#" + <% = xAg_IdButsuryuCenterSelect %>).val();
    } else if (cfIsMultchSelectBox(<% = xAg_IdButsuryuCenterSelect %>)){
        <%'マルチセレクトの場合、選択されている値をカンマ区切りで取得'%>
        xButsuryuCenterCdCsv = $("#" + <% = xAg_IdButsuryuCenterSelect %>).val().join(',');
	}
	
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_special/toriatsukai_thf420/toriatsukaiShohinGroup_thf420_Select_ajax.asp"
		  , { strSelectId				   : "<% = xId_SelectBox %>"
			, intMode					   : agSelect_Common_Mode
			, lngLogonKigyoCd			   : agSelect_Common_LogonKigyoCd
			, strLogonUserId			   : agSelect_Common_LogonUserId
			, intTenpoKubun				   : agSelect_Common_TenpoKubun
			, strKitenDay				   : agSelect_Common_KitenDay
			, lngSelKigyoCd				   : xSelKigyoCd
			, strSelTenpoIndex			   : xSelTenpo
			, lngButsuryuCenterCd   	   : xButsuryuCenterCdCsv
			, intFlgNoSelect			   : <% = xAg_FlagNoSelect %>
			, intValueType				   : <% = xAg_ValueType %>
			, blnDebugMode				   : "<% = vblnDebugMode %>"
			, intDefaultDBConnection	   : "<% = agintDefaultDBConnection %>"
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
