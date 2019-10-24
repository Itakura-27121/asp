<!-- MenuBumonSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : MenuBumonSelect_js.asp
'*  機能概要        : メニュー部門セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.17 店舗連動・部門連動追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 16.2.4   業態店舗区分に区分値３を追加 by 吉村
'*                  : Rev 16.2.18  メニューグループ連動追加 by 末永
'*                  : Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加 G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT追加 by 吉村
'*                  : Rev 17.2.3   「(ID名)_NoSelectLabelType」オプションを追加
'*                  :              「(ID名)_IdGyotaiSelect」オプションの実装 by 吉村
'************************************************************************

Sub csIncludeMenuBumonSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeMenuBumonSelectHeader_Param()
'*  機能概要    : メニュー部門セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId      : メニュー部門セレクトボックスのID（例："idMenuBumonSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode        : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_NoSelectLabelType: 選択なし項目のラベル区分(0:"選択無し"、17:"全てのメニュー部門")
'*              : ・(ID名)_ValueType        : 値の持ち方（0:ﾒﾆｭｰ部門CD、1:ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称、2:ﾒﾆｭｰ部門CD（名称をまとめる）、3:企業CD8桁+ﾒﾆｭｰ部門CD4桁（名称をまとめる）、その他:エラー）
'*              : ・(ID名)_GyotaiTenpoKubun : 業態店舗区分（0:業態メニュー部門と店舗メニュー部門のUNION、1:業態メニュー部門、2:店舗メニュー部門、3:店舗メニュー使用か業態メニュー使用かを判断）
'*              : ・(ID名)_IdKigyoSelect    : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdGyotaiSelect   : 連動させる業態セレクトボックスのID(例："idGyotaiSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect    : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_IdBumonSelect    : 連動させる部門セレクトボックスのID(例："idBumonSelector"・省略時連動無し)
'*              : ・(ID名)_IdMenuGroup      : 連動させるメニューグループセレクトボックスのID(例："idMenuGroupSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE)
'*              :   Value : ﾒﾆｭｰ部門CD
'*              :   Text  : ﾒﾆｭｰ部門名称
'*              : ・vintValueType＝1(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME)
'*              :   Value : ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称
'*              :   Text  : (ﾒﾆｭｰ部門CD)+ﾒﾆｭｰ部門名称
'*              : ・vintValueType＝2(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT)
'*              :   Value : ﾒﾆｭｰ部門CD
'*              :   Text  : (ﾒﾆｭｰ部門CD)+ﾒﾆｭｰ部門名称（複数時は「～　他」）
'*              : ・vintValueType＝3(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT)
'*              :   Value : 企業CD8桁+ﾒﾆｭｰ部門CD4桁
'*              :   Text  : (ﾒﾆｭｰ部門CD)+ﾒﾆｭｰ部門名称（複数時は「～　他」）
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
Dim xId_NoSelectLabelType
Dim xId_ValueType
Dim xId_GyotaiTenpoKubun
Dim xId_IdKigyoSelect
Dim xId_IdGyotaiSelect
Dim xId_IdTenpoSelect
Dim xId_IdBumonSelect
Dim xId_IdMenuGroup
Dim xId_FlagKeepSelected
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType   = xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_GyotaiTenpoKubun	= xId_SelectBox & "_GyotaiTenpoKubun"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_IdGyotaiSelect		= xId_SelectBox & "_IdGyotaiSelect"
	xId_IdTenpoSelect		= xId_SelectBox & "_IdTenpoSelect"
	xId_IdBumonSelect		= xId_SelectBox & "_IdBumonSelect"
	xId_IdMenuGroup			= xId_SelectBox & "_IdMenuGroup"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_GyotaiTenpoKubun
Dim xAg_IdKigyoSelect
Dim xAg_IdGyotaiSelect
Dim xAg_IdTenpoSelect
Dim xAg_IdBumonSelect
Dim xAg_IdMenuGroup
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType   = "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_GyotaiTenpoKubun	= "ag_" & xId_SelectBox & "_GyotaiTenpoKubun"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdGyotaiSelect		= "ag_" & xId_SelectBox & "_IdGyotaiSelect"
	xAg_IdTenpoSelect		= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_IdBumonSelect		= "ag_" & xId_SelectBox & "_IdBumonSelect"
	xAg_IdMenuGroup			= "ag_" & xId_SelectBox & "_IdMenuGroup"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			%> = "0";
var <% = xAg_FlagNoSelect		%> = "1";
var <% = xAg_NoSelectLabelType  %> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType			%> = "<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_GyotaiTenpoKubun	%> = "<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION %>";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_IdGyotaiSelect		%> = "";
var <% = xAg_IdTenpoSelect		%> = "";
var <% = xAg_IdBumonSelect		%> = "";
var <% = xAg_IdMenuGroup		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
        if ($("#<% = xId_NoSelectLabelType  %>").size() != 0) {<% = xAg_NoSelectLabelType   %> = $("#<% = xId_NoSelectLabelType     %>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_GyotaiTenpoKubun	%>").size() != 0) {<% = xAg_GyotaiTenpoKubun	%> = $("#<% = xId_GyotaiTenpoKubun	%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
		if ($("#<% = xId_IdGyotaiSelect		%>").size() != 0) {<% = xAg_IdGyotaiSelect		%> = $("#<% = xId_IdGyotaiSelect	%>").val();}
		if ($("#<% = xId_IdTenpoSelect		%>").size() != 0) {<% = xAg_IdTenpoSelect		%> = $("#<% = xId_IdTenpoSelect		%>").val();}
		if ($("#<% = xId_IdBumonSelect		%>").size() != 0) {<% = xAg_IdBumonSelect		%> = $("#<% = xId_IdBumonSelect		%>").val();}
		if ($("#<% = xId_IdMenuGroup		%>").size() != 0) {<% = xAg_IdMenuGroup			%> = $("#<% = xId_IdMenuGroup		%>").val();}
		if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT %>":
			<% = xAg_IsValueUnique %> = false;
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
	' ・メニューグループ選択(シングルセレクト)が存在する場合 ⇒ メニューグループ選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・部門選択(シングルセレクト)が存在する場合 ⇒ 部門選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・業態選択(シングルセレクト)が存在する場合 ⇒ 業態選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
    if (<% = xAg_IdMenuGroup %> != "" && cfIsSingleSelectBox(<% = xAg_IdMenuGroup %>)) {
        $("#" + <% = xAg_IdMenuGroup %>).change(function(){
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
    } else if (<% = xAg_IdBumonSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>)) {
		if (<% = xAg_GyotaiTenpoKubun %> != "<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI %>") {
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：業態店舗区分が不正です。部門連動が有効な場合、店舗メニュー部門は表示できません");
			<% End If %>
			<% = xAg_GyotaiTenpoKubun %> = "<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI %>";
		}
		$("#" + <% = xAg_IdBumonSelect %>).change(function(){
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
    } else if (<% = xAg_IdGyotaiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
        $("#" + <% = xAg_IdGyotaiSelect %>).change(function(){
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
	<% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
	$("#<% = xId_SelectBox %>").prop("disabled", true);
	
	<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） %>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	<%' 選択業態の値取得（業態選択(シングルセレクト)が存在する場合） %>
	var xSelGyotai = 0;
	if (<% = xAg_IdGyotaiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
		xSelGyotai = $("#" + <% = xAg_IdGyotaiSelect %>).val();
		if ($("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").val() == "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>") {
			xSelGyotai = xSelGyotai.substring(8) - 0;
		}
	}
	<%' 選択店舗の値取得（店舗選択(シングルセレクト)が存在する場合） %>
	var xSelTenpo = 0;
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	<%' 選択部門の値取得（部門選択(シングルセレクト)が存在する場合） %>
	var xSelBumon = 0;
	if (<% = xAg_IdBumonSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>)) {
		xSelBumon = $("#" + <% = xAg_IdBumonSelect %>).val();
		if ($("#" + <% = xAg_IdBumonSelect %> + "_ValueType").val() == "<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>") {
			xSelBumon = xSelBumon.substring(0,4) - 0;
		}
	}
	<%' 選択メニューグループの値取得（メニューグループ選択(シングルセレクト)が存在する場合） %>
	var xSelMenuGroup = 0;
	if (<% = xAg_IdMenuGroup %> != "" && cfIsSingleSelectBox(<% = xAg_IdMenuGroup %>)) {
	    xSelMenuGroup = $("#" + <% = xAg_IdMenuGroup %>).val();
	    if ($("#" + <% = xAg_IdMenuGroup %> + "_ValueType").val() == "<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_NAME %>") {
	        xSelMenuGroup = xSelMenuGroup.substring(0,4) - 0;
	    }
	}
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_param/menu_bumon/MenuBumonSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, strSelGyotai				: xSelGyotai
			, strSelTenpo				: xSelTenpo
			, strSelBumon				: xSelBumon
            , strSelMenuGroup           : xSelMenuGroup
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
            , intNoSelectLabelType      : <% = xAg_NoSelectLabelType %>
			, intGyotaiTenpoKubun		: <% = xAg_GyotaiTenpoKubun %>
			, intValueType				: <% = xAg_ValueType %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
