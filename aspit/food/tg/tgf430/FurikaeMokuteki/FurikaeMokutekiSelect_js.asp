<!-- FurikaeMokutekiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : FurikaeMokutekiSelect_js.asp
'*  機能概要        : 振替目的セレクトJavascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.11.19 新規作成 by 成尾
'*                  : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************

Sub asIncludeFurikaeMokutekiSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeFurikaeMokutekiSelectHeader_Param()
'*  機能概要    : 振替目的セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 振替目的セレクトボックスのID（例："idFurikaeMokutekiSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_ValueType        : 値の持ち方（0:地区CD、1:企業CD8桁+地区CD4桁、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect    : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_ComType          : 3：本部 4:店舗
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 振替目的CD
'*              :   Text  : 振替目的
'*              : ・vintValueType＝1(G_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_KIGYO_FURIKAEMOKUTEKI)
'*              :   Value : 企業CD8桁+振替目的CD4桁
'*              :   Text  : 振替目的
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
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
Dim xId_FlagKeepSelected
Dim xId_ComType
Dim xId_HaisouFurikaeTenpoFlg

	xId_InitValue			     = xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		     = xId_SelectBox & "_FlagNoSelect"
	xId_ValueType			     = xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect		     = xId_SelectBox & "_IdKigyoSelect"
	xId_FlagKeepSelected	     = xId_SelectBox & "_FlagKeepSelected"
	xId_ComType                  = xId_SelectBox & "_ComType"
	xId_HaisouFurikaeTenpoFlg    = xId_SelectBox & "_HaisouFurikaeTenpoFlg"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			    '設定値
Dim xAg_IsValueUnique		    'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			    '初期表示フラグ
Dim xAg_DisabledFlag		    '不活性フラグ
Dim xAg_LoadFlag			    'ロード中フラグ
Dim xAg_ComType
Dim xAg_HaisouFurikaeTenpoFlg   '配送部門振替店舗制御フラグ

	xAg_InitValue			      = "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		      = "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_ValueType			      = "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect		      = "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_FlagKeepSelected	      = "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			      = "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		      = "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			      = "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		      = "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			      = "ag_" & xId_SelectBox & "_LoadFlag"
	xAg_ComType                   = "ag_" & xId_SelectBox & "_ComType"
	xAg_HaisouFurikaeTenpoFlg     = "ag_" & xId_SelectBox & "_HaisouFurikaeTenpoFlg"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			            %> = "0";
var <% = xAg_FlagNoSelect		            %> = "1";
var <% = xAg_ValueType			            %> = "<% = P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect		            %> = "";
var <% = xAg_FlagKeepSelected	            %> = "0";
var <% = xAg_SetValue			            %> = "0";
var <% = xAg_IsValueUnique		            %> = false;
var <% = xAg_InitFlag			            %> = true;
var <% = xAg_DisabledFlag		            %> = false;
var <% = xAg_LoadFlag			            %> = false;
var <% = xAg_ComType 			            %> = "4";   //デフォルト店舗ログインのみ
var <% = xAg_HaisouFurikaeTenpoFlg 			%> = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			       %>").size() != 0) {<% = xAg_InitValue			    %> = $("#<% = xId_InitValue			        %>").val();}
		if ($("#<% = xId_FlagNoSelect		       %>").size() != 0) {<% = xAg_FlagNoSelect		        %> = $("#<% = xId_FlagNoSelect		        %>").val();}
		if ($("#<% = xId_ValueType			       %>").size() != 0) {<% = xAg_ValueType			    %> = $("#<% = xId_ValueType			        %>").val();}
		if ($("#<% = xId_IdKigyoSelect		       %>").size() != 0) {<% = xAg_IdKigyoSelect		    %> = $("#<% = xId_IdKigyoSelect		        %>").val();}
		if ($("#<% = xId_FlagKeepSelected	       %>").size() != 0) {<% = xAg_FlagKeepSelected	        %> = $("#<% = xId_FlagKeepSelected	        %>").val();}
		if ($("#<% = xId_ComType                   %>").size() != 0) {<% = xAg_ComType         	        %> = $("#<% = xId_ComType       	        %>").val();}
		if ($("#<% = xId_HaisouFurikaeTenpoFlg     %>").size() != 0) {<% = xAg_HaisouFurikaeTenpoFlg   	%> = $("#<% = xId_HaisouFurikaeTenpoFlg    	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_KIGYO_FURIKAEMOKUTEKI %>":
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
	' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			afLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
			});
		}
	} else {
		afLoadSelect_<% = xId_SelectBox %>();
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
				afLoadSelect_<% = xId_SelectBox %>();
			});
		}
	}
})
<%
'************************************************************************
'*  JS関数名    : afLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
%>
function afLoadSelect_<% = xId_SelectBox %>() {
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

	csAspitLoad({
	    selector   : "#<% = xId_SelectBox %>"
        ,name       : "afLoadSelect_<% = xId_SelectBox %>"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/furikaeMokuteki/furikaeMokutekiSelect_ajax.asp"
        ,data       : {   strSelectId               : "<% = xId_SelectBox %>"
			            , intMode                   : agSelect_Common_Mode
			            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
			            , strLogonUserId            : agSelect_Common_LogonUserId
			            , intTenpoKubun             : agSelect_Common_TenpoKubun
			            , strKitenDay               : agSelect_Common_KitenDay
			            , lngSelKigyoCd             : xSelKigyoCd
			            , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
			            , intValueType              : <% = xAg_ValueType %>
                        , intHaisouFurikaeTenpoFlg  : <% = xAg_HaisouFurikaeTenpoFlg %>
			            , blnDebugMode              : "<% = vblnDebugMode %>"
			            , xlngComType               : <% = xAg_ComType %>
			           }
        ,success    :  afLoadSelect_<% = xId_SelectBox %>_CallBack // 正常系処理

	});


}
function afLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
    switch(text) {
        case "<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE%>":
            afShowMessage("<%= MSG_ERR001%>");
            break;
        case "<%=G_CON_RESULT_CODE_NG%>":
            afShowMessage("<%= MSG_ERR057%>");
            break;
        default:
            <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
            Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	        %>
            break;
    }
}
//-->
</script>
<%
End Sub
%>
