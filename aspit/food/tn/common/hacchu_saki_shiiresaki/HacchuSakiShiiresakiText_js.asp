<!-- HacchuSakiShiiresakiText_js.asp -->
<%
'************************************************************************
'*  モジュール名    : HacchuSakiShiiresakiText_js.asp
'*  機能概要        : 発注先仕入先(仕入先発注用)テキスト検索共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************

'■定数（値の持ち方）
Const G_CON_HACCHU_SAKI_SHIIRESAKI_TEXT_VALUE_TYPE_CODE				= 0		'発注先仕入先CD

Sub csIncludeHacchuSakiShiiresakiTextHeader_TN(ByVal vstrTextFieldId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuSakiShiiresakiTextHeader_TN()
'*  機能概要    : 発注先仕入先テキスト検索用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrTextFieldId : 発注先仕入先テキスト検索のID（例："strHacchuSakiShiiresakiText"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_ValueType     : 値の持ち方（0:発注先仕入先CD(※初期値)、その他:エラー）
'*              : ・(ID名)_IdLabel       : ラベルのID。省略時、「(ID名)_Label」。
'*              : ・(ID名)_IdSelect      : セレクトボックスのID。省略時、「(ID名)_Select」。
'*              : ・(ID名)_InitValue     : セレクトボックスの初期選択値。
'*              : テキスト検索の中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_HACCHU_SAKI_SHIIRESAKI_TEXT_VALUE_TYPE_CODE)
'*              :   Value : 発注先仕入先CD
'*              :   Label : 仕入先名称
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（テキスト検索ID）
Dim xId_TextFieldId
	xId_TextFieldId = cfNullToDefault(vstrTextFieldId, "")
	If xId_TextFieldId = "" Then
		Exit Sub
	End If

'■変数（hiddenのID）
Dim xId_ValueType
Dim xId_IdLabel
Dim xId_IdSelect
Dim xId_InitValue
	xId_ValueType			= xId_TextFieldId & "_ValueType"
	xId_IdLabel				= xId_TextFieldId & "_IdLabel"
	xId_IdSelect			= xId_TextFieldId & "_IdSelect"
	xId_InitValue			= xId_TextFieldId & "_InitValue"

'■変数（javaScript変数）
Dim xAg_ValueType
Dim xAg_IdLabel
Dim xAg_IdSelect
Dim xAg_InitValue
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_ValueType			= "ag_" & xId_TextFieldId & "_ValueType"
	xAg_IdLabel				= "ag_" & xId_TextFieldId & "_IdLabel"
	xAg_IdSelect			= "ag_" & xId_TextFieldId & "_IdSelect"
	xAg_InitValue			= "ag_" & xId_TextFieldId & "_InitValue"
	xAg_LoadFlag			= "ag_" & xId_TextFieldId & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_ValueType			%> = "<% = G_CON_HACCHU_SAKI_SHIIRESAKI_TEXT_VALUE_TYPE_CODE %>";
var <% = xAg_IdLabel			%> = "<% = xId_TextFieldId %>_Label";
var <% = xAg_IdSelect			%> = "<% = xId_TextFieldId %>_Select";
var <% = xAg_InitValue			%> = "0";
var <% = xAg_LoadFlag			%> = false;

$(function(){
	var $textfield = $("#<% = xId_TextFieldId %>");
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	if ($textfield.size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_ValueType	%>").size() != 0) {<% = xAg_ValueType	%> = $("#<% = xId_ValueType	%>").val();}
		if ($("#<% = xId_IdLabel	%>").size() != 0) {<% = xAg_IdLabel		%> = $("#<% = xId_IdLabel	%>").val();}
		if ($("#<% = xId_IdSelect	%>").size() != 0) {<% = xAg_IdSelect	%> = $("#<% = xId_IdSelect	%>").val();}
		if ($("#<% = xId_InitValue	%>").size() != 0) {<% = xAg_InitValue	%> = $("#<% = xId_InitValue	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_HACCHU_SAKI_SHIIRESAKI_TEXT_VALUE_TYPE_CODE %>":
			break;
		default:
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
			<% End If %>
			return;
		}
		
		<%
		' 初期ロード時・リセット時・フォーカスロスト時・エンター押下時にテキスト検索を呼び出す'
		%>
		{
			cfExecuteTextSearch_<% = xId_TextFieldId %>();
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					cfExecuteTextSearch_<% = xId_TextFieldId %>();
				});
			}
			$textfield.blur(function (){
				cfExecuteTextSearch_<% = xId_TextFieldId %>();
			});
			$textfield.keypress(function (e) {
				if (cfIsKeyPressEnter(e)) {cfExecuteTextSearch_<% = xId_TextFieldId %>();}
			});
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfExecuteTextSearch_(ID名)
'*  機能概要    : テキスト検索の内容初期化処理
'*  引数        : vValue : セレクト初期値
'*  備考        : 
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteTextSearch_<% = xId_TextFieldId %>(vValue) {
	var $textfield = $("#<% = xId_TextFieldId %>");
	var $namelabel = $("#" + <% = xAg_IdLabel %>);
	var $select = $("#" + <% = xAg_IdSelect %>);
	<%' アイテムが無い場合は処理を抜ける '%>
	if ($textfield.length == 0 || $namelabel.length == 0 || $select.length == 0) {
		<% If vblnDebugMode Then %>
		alert("デバッグモード警告：'<% = xId_TextFieldId %>'または'" + <% = xAg_IdLabel %> + "'または'" + <% = xAg_IdSelect %> + "'がありません");
		<% End If %>
		return;
	}
	if (<% = xAg_LoadFlag %>) return;
	try {
		<% = xAg_LoadFlag %> = true;
		if (vValue) {
			<% = xAg_InitValue %> = vValue;
		} else {
			if ($("#<% = xId_InitValue %>").size() != 0) {<% = xAg_InitValue %> = $("#<% = xId_InitValue %>").val();}
		}
		<%' 入力値検証 '%>
		if (!cfValidateTextSearch_<% = xId_TextFieldId %>($textfield)) {
			$select.val("");
			$select.hide();
			$namelabel.html("");
			$namelabel.show();
			return;
		}
		<%' Ajax処理実施 '%>
		var xDataMap = 
		{ strTextFieldId			: "<% = xId_TextFieldId %>"
		, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
		, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
		, intValueType				: <% = xAg_ValueType %>
		, strCode					: $textfield.val()
		, blnDebugMode				: "<%' = vblnDebugMode %>"
		, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
		}
		if ($.fn.jquery === "1.5.1") {
			$.ajax({
				  url		 : "../../../food/tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiText_ajax.asp"
				, cache 	 : false
				, data		 : xDataMap
				, timeout	 : <% = X_CON_AJAX_TIMEOUT %>
				, type		 : "POST"
			})
			.success(function(text) {
				cfExecuteTextSearch_<% = xId_TextFieldId %>_Done(text);
			})
			.error(function(text) {
				cfExecuteTextSearch_<% = xId_TextFieldId %>_Failed(text);
			})
			.complete(function(text) {
				csSessionCheck_Ajax(text);
			});
		} else {
			$.ajax({
				  url		 : "../../../food/tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiText_ajax.asp"
				, cache 	 : false
				, data		 : xDataMap
				, timeout	 : <% = X_CON_AJAX_TIMEOUT %>
				, type		 : "POST"
			})
			.done(function(text) {
				cfExecuteTextSearch_<% = xId_TextFieldId %>_Done(text);
			})
			.fail(function(text) {
				cfExecuteTextSearch_<% = xId_TextFieldId %>_Failed(text);
			})
			.always(function(text) {
				csSessionCheck_Ajax(text);
			});
		}
	} finally {
		<% = xAg_LoadFlag %> = false;
	}
}
function cfValidateTextSearch_<% = xId_TextFieldId %>($textfield) {
	cfValidateSQL_jQueryObj($textfield);
	if ($textfield.val() == "") {
		return false;
	}
	if (!cfValidateIsSyokuzaiCd_jQueryObj($textfield,1)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($textfield, 20)) {
		return false;
	}
	return true;
}
function cfExecuteTextSearch_<% = xId_TextFieldId %>_Done(text) {
	var $namelabel = $("#" + <% = xAg_IdLabel %>);
	var $select = $("#" + <% = xAg_IdSelect %>);
	try {
		var xResult = $.parseJSON(text);
		$namelabel.text(xResult.strLabel);
		if ($select.length > 0) {
			$select.html(xResult.strOptions);
			if (xResult.intDataListCnt != 1) {
				$select.val(<% = xAg_InitValue %>);
			}
			$select.toggle(xResult.intDataListCnt > 1);
			$namelabel.toggle(xResult.intDataListCnt <= 1);
			<%'window.console.log("cfExecuteTextSearch: $select.val()=" + $select.val());'%>
			<%' セレクトボックス変更イベントの起動 '%>
			$select.trigger("change");
		}
	} catch (e) {
		<%' JSONのparseエラー '%>
		<% If vblnDebugMode Then %>
		$("#<% = xAg_IdLabel %>").html("parseJSON Error : \n" + text);
		<% End If %>
		if (window.console) {
			window.console.log("parseJSON Error");
			window.console.log(e);
			window.console.log(text);
		}
	}
}
function cfExecuteTextSearch_<% = xId_TextFieldId %>_Failed(text) {
	<%' ajaxエラー '%>
	<% If vblnDebugMode Then %>
	$("#<% = xAg_IdLabel %>").html(text);
	<% Else %>
	<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
	if (window.console) {
		window.console.log(text);
	}
	<% End If %>
}
//-->
</script>
<%
End Sub
%>
