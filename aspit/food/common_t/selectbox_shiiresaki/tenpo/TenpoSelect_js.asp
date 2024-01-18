<!-- TenpoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : TenpoSelect_js.asp
'*  機能概要        : 店舗セレクト(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 14.4.11  「(ID名)_FlagNoSelect」に値2を追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.3.18  「FlagKeepSelected」のマルチセレクト時バグを修正 by 吉村
'*                  : Rev 17.9.25  No.17_040 タイムアウトを無効化 by 鈴木
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'*                  : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）「(ID名)_IsChoai」「(ID名)_ExcludeUnavailable」を追加 by 廣瀬
'************************************************************************

Sub csIncludeTenpoSelectHeader_Shiiresaki(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpoSelectHeader_Shiiresaki()
'*  機能概要    : 店舗セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 店舗セレクトボックスのID（例："idTenpoSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(企業)が選択無しの場合選択無しのみ))
'*              : ・(ID名)_FlagTenpoTanka    : 店舗単価適用フラグ(0:適用しない 1:適用する 9:全て)
'*              : ・(ID名)_FlagHacchuBunrui  : 発注分類必須フラグ(0:なし 1:発注分類必須)
'*              : ・(ID名)_ValueType         : 値の持ち方（100:店舗CD、101:企業CD8桁+店舗CD4桁、その他:エラー）
'*              : ・(ID名)_IdEigyoshoSelect  : 連動させる連動元セレクトボックスのID(例："idEigyoshoSelector"・省略時連動無し)
'*              : ・(ID名)_IdKigyoSelect     : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected  : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_ThisTenpoKubun    : このセレクトボックス専用の店舗区分
'*              : ・(ID名)_NoSelectLabelType : 選択なし項目のラベル区分
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 店舗CD
'*              :   Text  : 店舗名称
'*              : ・vintValueType＝1(G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO)
'*              :   Value : 企業CD8桁+店舗CD4桁
'*              :   Text  : 店舗名称
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 16.1.13  選択無し表示ラベル変更対応 by 鈴木
'*              : Rev 17.9.25  No.17_040　タイムアウトを無効化 by 鈴木
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）「(ID名)_IsChoai」「(ID名)_ExcludeUnavailable」を追加 by 廣瀬
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 0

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
Dim xId_FlagTenpoTanka
Dim xId_FlagHacchuBunrui
Dim xId_ValueType
Dim xId_IsChoai
Dim xId_ExcludeUnavailable
Dim xId_IdEigyoshoSelect
Dim xId_IdKigyoSelect
Dim xId_FlagKeepSelected
Dim xId_ThisTenpoKubun
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_FlagTenpoTanka		= xId_SelectBox & "_FlagTenpoTanka"
	xId_FlagHacchuBunrui	= xId_SelectBox & "_FlagHacchuBunrui"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_IsChoai				= xId_SelectBox & "_IsChoai"
	xId_ExcludeUnavailable	= xId_SelectBox & "_ExcludeUnavailable"
	xId_IdEigyoshoSelect	= xId_SelectBox & "_IdEigyoshoSelect"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"
	xId_ThisTenpoKubun		= xId_SelectBox & "_ThisTenpoKubun"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_DisableAutoLinkage
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_FlagTenpoTanka
Dim xAg_FlagHacchuBunrui
Dim xAg_ValueType
Dim xAg_IsChoai
Dim xAg_ExcludeUnavailable
Dim xAg_IdEigyoshoSelect
Dim xAg_IdKigyoSelect
Dim xAg_FlagKeepSelected
Dim xAg_ThisTenpoKubun
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
    xAg_DisableAutoLinkage  = "ag_" & xId_SelectBox & "_DisableAutoLinkage"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_FlagTenpoTanka		= "ag_" & xId_SelectBox & "_FlagTenpoTanka"
	xAg_FlagHacchuBunrui	= "ag_" & xId_SelectBox & "_FlagHacchuBunrui"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IsChoai				= "ag_" & xId_SelectBox & "_IsChoai"
	xAg_ExcludeUnavailable	= "ag_" & xId_SelectBox & "_ExcludeUnavailable"
	xAg_IdEigyoshoSelect	= "ag_" & xId_SelectBox & "_IdEigyoshoSelect"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_ThisTenpoKubun		= "ag_" & xId_SelectBox & "_ThisTenpoKubun"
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
var <% = xAg_DisableAutoLinkage %> = "0";
var <% = xAg_FlagNoSelect		%> = "1";
var <% = xAg_NoSelectLabelType	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_FlagTenpoTanka		%> = "9";
var <% = xAg_FlagHacchuBunrui	%> = "0";
var <% = xAg_ValueType			%> = "<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IsChoai			%> = "0";
var <% = xAg_ExcludeUnavailable	%> = "0";
var <% = xAg_IdEigyoshoSelect	%> = "";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
var <% = xAg_ThisTenpoKubun		%> = "";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        cfInitialze_Select_<% = xId_SelectBox %>();
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
        
        if (<% = xAg_DisableAutoLinkage %> !== "1") {
            cfBindAutoLinkage_<% = xId_SelectBox %>();
        }
    }
})
<%
'************************************************************************
'*  JS関数名    : cfInitialze_Select_(ID名)
'*  機能概要    : 変数の初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.18  新規作成 by 吉村
'************************************************************************
%>
function cfInitialze_Select_<% = xId_SelectBox %>() {
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType	%>").val();}
		if ($("#<% = xId_FlagTenpoTanka		%>").size() != 0) {<% = xAg_FlagTenpoTanka		%> = $("#<% = xId_FlagTenpoTanka	%>").val();}
		if ($("#<% = xId_FlagHacchuBunrui	%>").size() != 0) {<% = xAg_FlagHacchuBunrui	%> = $("#<% = xId_FlagHacchuBunrui	%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_IsChoai			%>").size() != 0) {<% = xAg_IsChoai				%> = $("#<% = xId_IsChoai			%>").val();}
		if ($("#<% = xId_ExcludeUnavailable	%>").size() != 0) {<% = xAg_ExcludeUnavailable	%> = $("#<% = xId_ExcludeUnavailable %>").val();}
		if ($("#<% = xId_IdEigyoshoSelect	%>").size() != 0) {<% = xAg_IdEigyoshoSelect	%> = $("#<% = xId_IdEigyoshoSelect	%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
		if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
		if ($("#<% = xId_ThisTenpoKubun		%>").size() != 0) {<% = xAg_ThisTenpoKubun		%> = $("#<% = xId_ThisTenpoKubun	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO %>":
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
}
<%
'************************************************************************
'*  JS関数名    : cfBindAutoLinkage_(ID名)
'*  機能概要    : 自動連動設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.18  新規作成 by 吉村
'************************************************************************
%>
function cfBindAutoLinkage_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
		<%'
		' 親セレクトボックスとの連動を設定
		' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・親セレクトが存在しない場合				 ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
		%>
		if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
			$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
				if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
					if ($("#<% = xId_SelectBox %>").prop("multiple")) {
						<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
					} else {
						<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
					}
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
            if (<% = xAg_IdEigyoshoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
                //営業所連動あり
                $("#" + <% = xAg_IdEigyoshoSelect %>).change(function(){
                    if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                        if ($("#<% = xId_SelectBox %>").prop("multiple")) {
                            <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
                        } else {
                            <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                        }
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
                //連動無し
    			cfLoadSelect_<% = xId_SelectBox %>();
    			if (agSelect_Common_FormId != "") {
    				$("#" + agSelect_Common_FormId).bind("reset", function() {
    					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
    					<% = xAg_InitFlag %> = true;
    					cfLoadSelect_<% = xId_SelectBox %>();
    				});
    			}
            }
		}
    }
}
<%'
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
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

    <%' 選択営業所CD取得 '%>
    var xEigyoshoCode = agSelect_Common_LogonEigyoshoCd;
    if (<% = xAg_IdEigyoshoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
        xEigyoshoCode = $("#" + <% = xAg_IdEigyoshoSelect %>).val();
    }

	<%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） '%>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_shiiresaki/tenpo/TenpoSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: xEigyoshoCode
			, intTenpoKubun				: (<% = xAg_ThisTenpoKubun %> == "") ? agSelect_Common_TenpoKubun : <% = xAg_ThisTenpoKubun %>
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intFlgTenpoTanka			: <% = xAg_FlagTenpoTanka %>
			, intFlgHacchuBunrui		: <% = xAg_FlagHacchuBunrui %>
			, intValueType				: <% = xAg_ValueType %>
			, intIsChoai				: <% = xAg_IsChoai %>
			, intExcludeUnavailable		: <% = xAg_ExcludeUnavailable %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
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
