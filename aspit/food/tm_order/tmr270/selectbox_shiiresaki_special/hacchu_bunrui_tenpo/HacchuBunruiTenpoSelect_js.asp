<!-- HacchuBunruiTenpoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpoSelect_js.asp
'*  機能概要        : 店舗発注分類セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.4.24 新規作成 by 原田
'************************************************************************

Sub asIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki_Special(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki_Special()
'*  機能概要    : 店舗発注分類セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 店舗発注分類セレクトボックスのID（例："idHacchuBunruiSelector_Tenpo"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_ValueType        : 値の持ち方（100:発注分類CD、101:発注分類CD4桁+発注分類名称、102:業態CD4桁+店舗CD4桁+発注分類CD4桁、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect    : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect    : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_Year             : 基準日（年）
'*              : ・(ID名)_Month            : 基準日（月）
'*              : ・(ID名)_Day              : 基準日（日）
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝100(G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 発注分類CD
'*              :   Text  : 発注分類名称
'*              : ・vintValueType＝101(G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME)
'*              :   Value : 発注分類CD4桁+発注分類名称
'*              :   Text  : (発注分類CD)+発注分類名称
'*              : ・vintValueType＝102(G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE)
'*              :   Value : 業態CD4桁+店舗CD4桁+発注分類CD4桁
'*              :   Text  : 発注分類名称（業態発注分類は先頭に'(業態)'付加）
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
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
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
Dim xId_Year
Dim xId_Month
Dim xId_Day
Dim xId_KizyunFlg
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_IdTenpoSelect		= xId_SelectBox & "_IdTenpoSelect"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"
	xId_Year	            = xId_SelectBox & "_Year"
	xId_Month	            = xId_SelectBox & "_Month"
	xId_Day	                = xId_SelectBox & "_Day"
	xId_KizyunFlg           = xId_SelectBox & "_KizyunFlg"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
Dim xAg_Year
Dim xAg_Month
Dim xAg_Day
Dim xAg_KizyunFlg
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdTenpoSelect		= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	xAg_Year			    = "ag_" & xId_SelectBox & "_Year"
	xAg_Month			    = "ag_" & xId_SelectBox & "_Month"
	xAg_Day			        = "ag_" & xId_SelectBox & "_Day"
	xAg_KizyunFlg			= "ag_" & xId_SelectBox & "_KizyunFlg"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			%> = "0";
var <% = xAg_FlagNoSelect		%> = "1";
var <% = xAg_NoSelectLabelType	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType			%> = "<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_IdTenpoSelect		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;
var <% = xAg_Year	            %> = "9999";
var <% = xAg_Month	            %> = "99";
var <% = xAg_Day	            %> = "99";
var <% = xAg_KizyunFlg	        %> = true;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType	%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
		if ($("#<% = xId_IdTenpoSelect		%>").size() != 0) {<% = xAg_IdTenpoSelect		%> = $("#<% = xId_IdTenpoSelect		%>").val();}
		if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
		if ($("#<% = xId_Year	            %>").size() != 0) {<% = xAg_Year	            %> = $("#<% = xId_Year	            %>").val();}
		if ($("#<% = xId_Month	            %>").size() != 0) {<% = xAg_Month	            %> = $("#<% = xId_Month	            %>").val();}
		if ($("#<% = xId_Day            	%>").size() != 0) {<% = xAg_Day             	%> = $("#<% = xId_Day	            %>").val();}
		if ($("#<% = xId_KizyunFlg          %>").size() != 0) {<% = xAg_KizyunFlg           %> = $("#<% = xId_KizyunFlg	        %>").val();}		
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>":
		case "<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME %>":
		case "<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>":
		case "<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>":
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
		
	//年月日------------------------------------------------------------------------
	$("#" + <% = xAg_Year %>).change(function(){
		if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
			<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
			<% = xAg_InitFlag %> = true;
		}
		afLoadSelect_<% = xId_SelectBox %>();
	});
	$("#" + <% = xAg_Month %>).change(function(){
		if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
			<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
			<% = xAg_InitFlag %> = true;
		}
		afLoadSelect_<% = xId_SelectBox %>();
	});
	$("#" + <% = xAg_Day %>).change(function(){
		if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
			<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
			<% = xAg_InitFlag %> = true;
		}
		afLoadSelect_<% = xId_SelectBox %>();
	});
	//------------------------------------------------------------------------------
	
	<%
	' 親セレクトボックスとの連動を設定
	' ・店舗(シングルセレクト)が存在する場合     ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		$("#" + <% = xAg_IdTenpoSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			afLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
			});
		}
	} else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			afLoadSelect_<% = xId_SelectBox %>();
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
			});
		}
	} else {
		afLoadSelect_<% = xId_SelectBox %>();
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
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
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function afLoadSelect_<% = xId_SelectBox %>() { 
    if($("#rdoUnit_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true){
        return false;
    }
    
    <% = xAg_KizyunFlg %> = true;
	//基準日チェック（管理者ﾛｸﾞｲﾝ時）
    <% If apstrComType_Sub = CON_ASPIT Then %>
        if (($("#idRecordYear").val() == "" && $("#idRecordMonth").val() == "99" && $("#idRecordDay").val() == "99") == false) {            
            //--NULLチェック
            if ($("#idRecordYear").val() == "" || $("#idRecordMonth").val() == "99" || $("#idRecordDay").val() == "99"){
               <% = xAg_KizyunFlg %> = false; 
            }            
            //--全角⇒半角
            cfConvertToHankaku_ById('idRecordYear');
            //--基準日数値
            if (!afValidateIsNumeric_ById("idRecordYear")){<% = xAg_KizyunFlg %> = false; }
            //--基準日範囲
            if ($("#idRecordYear").text() != ""){
                if (!afValidateYearRange_ById("idRecordYear")){<% = xAg_KizyunFlg %> = false; }
            }            
            //--妥当性チェック
            if (!afValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {<% = xAg_KizyunFlg %> = false; }                        
         }  
	<% End If %>
	
    //基準日チェック（管理者以外ﾛｸﾞｲﾝ）
	<% If Not apstrComType_Sub = CON_ASPIT Then %>
	    // 基準日・妥当性チェック
        if (($("#idRecordYear").val() == "9999" && $("#idRecordMonth").val() == "99" && $("#idRecordDay").val() == "99") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "9999" || $("#idRecordMonth").val() == "99" || $("#idRecordDay").val() == "99"){
                <% = xAg_KizyunFlg %> = false;
            }
            //--妥当性チェック
            if (!afValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) { <% = xAg_KizyunFlg %> = false; }
         } 	
    <% End If %>
    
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
	
	<%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） %>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	<%' 選択店舗CD取得（店舗選択(単一選択フォームアイテム)が存在する場合） %>
	var xSelTenpo = 0;
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	<%' 選択基準日取得 '%>		
	var xSelYear    = $("#" + <% = xAg_Year %>).val();
	var xSelMonth   = $("#" + <% = xAg_Month %>).val();
	var	xSelDay     = $("#" + <% = xAg_Day %>).val();	
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../tmr270/selectbox_shiiresaki_special/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, strSelTenpo				: xSelTenpo
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intValueType				: <% = xAg_ValueType %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, strYear				    : xSelYear
			, strMonth				    : xSelMonth
			, strDay				    : xSelDay
			, blnKizyunFlg				: <% = xAg_KizyunFlg %>
			}
		  , function(text, status) {afLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function afLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
