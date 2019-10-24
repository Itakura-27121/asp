<!-- bankBranchSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名    : bankBranchSelect_js.asp
'*  機能概要        : 銀行支店セレクトJavascript処理
'*  備考            : 
'*  更新履歴        : Rev 17.1.18  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************


Sub asIncludeBankBranchSelectHeader(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeBankBranchSelectHeader()
'*  機能概要    : 銀行支店セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 銀行支店セレクトボックスのID（例："idKamokuSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(企業)が"選択無し"の場合選択無しのみ)
'*              : ・(ID名)_idGinkoSelect     : 連動させる銀行セレクトボックスのID(例："idGinkoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected  : 連動時値保持フラグ(0:保持しない 1:保持する)
'*  更新履歴    : Rev 17.1.18  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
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
Dim xId_idGinkoSelect
Dim xId_FlagKeepSelected
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_idGinkoSelect		= xId_SelectBox & "_idGinkoSelect"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_idGinkoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_idGinkoSelect		= "ag_" & xId_SelectBox & "_idGinkoSelect"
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
    var <% = xAg_idGinkoSelect		%> = "";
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
            if ($("#<% = xId_idGinkoSelect		%>").size() != 0) {<% = xAg_idGinkoSelect		%> = $("#<% = xId_idGinkoSelect		%>").val();}
            if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
            <% = xAg_SetValue %> = <% = xAg_InitValue %>;
        }
	
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・銀行選択(シングルセレクト)が存在する場合 ⇒ 銀行選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_idGinkoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_idGinkoSelect %>)) {
            $("#" + <% = xAg_idGinkoSelect %>).change(function(){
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
    '*  更新履歴    : Rev 17.1.18  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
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
        <% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
        $("#<% = xId_SelectBox %>").prop("disabled", true);
	
        <%' 選択銀行CD取得（企業選択(シングルセレクト)が存在する場合） %>
        var xSelGinkoCd = "0";
        if (<% = xAg_idGinkoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_idGinkoSelect %>)) {
            xSelGinkoCd = $("#" + <% = xAg_idGinkoSelect %>).val();
        }
        <%' Ajax処理実施 %>
        $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
        $("#<% = xId_SelectBox %>").load
            (  "../gmf010/bankBranchSelect_ajax.asp"
              , { strSelectId				: "<% = xId_SelectBox %>"
                , lngSelGinkoCd				: xSelGinkoCd
                , intFlgNoSelect			: <% = xAg_FlagNoSelect %>
                , blnDebugMode				: "<% = vblnDebugMode %>"
                , intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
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
