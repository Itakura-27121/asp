<!-- bankBranchSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名    : bankBranchSelect_js.asp
'*  機能概要        : 銀行支店セレクトJavascript処理
'*  備考            : 
'*  更新履歴        : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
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
'*  更新履歴    : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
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
    var <% cwStr(xAg_InitValue)			%> = "0";
    var <% cwStr(xAg_FlagNoSelect)		%> = "1";
    var <% cwStr(xAg_idGinkoSelect)		%> = "";
    var <% cwStr(xAg_FlagKeepSelected)	%> = "0";
    var <% cwStr(xAg_SetValue)			%> = "0";
    var <% cwStr(xAg_IsValueUnique)		%> = false;
    var <% cwStr(xAg_InitFlag)			%> = true;
    var <% cwStr(xAg_DisabledFlag)		%> = false;
    var <% cwStr(xAg_LoadFlag)			%> = false;
    var xInitFlagForGinkoCheck         = true;

    $(function(){
        <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
        if ($("#<% cwStr(xId_SelectBox) %>").size() != 0) {
            cfInitialze_Select_Common();
            if ($("#<% cwStr(xId_InitValue)			%>").size() != 0) {<% cwStr(xAg_InitValue)			%> = $("#<% cwStr(xId_InitValue)			%>").val();}
            if ($("#<% cwStr(xId_FlagNoSelect)		%>").size() != 0) {<% cwStr(xAg_FlagNoSelect)		%> = $("#<% cwStr(xId_FlagNoSelect)		%>").val();}
            if ($("#<% cwStr(xId_idGinkoSelect)		%>").size() != 0) {<% cwStr(xAg_idGinkoSelect)		%> = $("#<% cwStr(xId_idGinkoSelect)	%>").val();}
            if ($("#<% cwStr(xId_FlagKeepSelected)	%>").size() != 0) {<% cwStr(xAg_FlagKeepSelected)	%> = $("#<% cwStr(xId_FlagKeepSelected)	%>").val();}
            <% cwStr(xAg_SetValue) %> = <% cwStr(xAg_InitValue) %>;
        }
	
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・銀行選択(シングルセレクト)が存在する場合 ⇒ 銀行選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% cwStr(xAg_idGinkoSelect) %> != "" && cfIsSingleSelectBox(<% cwStr(xAg_idGinkoSelect) %>)) {
            $("#" + <% cwStr(xAg_idGinkoSelect) %>).change(function(){
                if (<% cwStr(xAg_FlagKeepSelected) %> == "1" && !<% cwStr(xAg_InitFlag) %>) {
                    <% cwStr(xAg_SetValue) %> = $("#<% cwStr(xId_SelectBox) %>").val();
                <% cwStr(xAg_InitFlag) %> = true;
                }
                afLoadSelect_<% cwStr(xId_SelectBox) %>();
            });
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% cwStr(xAg_SetValue) %> = <% cwStr(xAg_InitValue) %>;
                    <% cwStr(xAg_InitFlag) %> = true;
                });
            }
        } else {
            afLoadSelect_<% cwStr(xId_SelectBox) %>();
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% cwStr(xAg_SetValue) %> = <% cwStr(xAg_InitValue) %>;
                    <% cwStr(xAg_InitFlag) %> = true;
                    afLoadSelect_<% cwStr(xId_SelectBox) %>();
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
    '*  更新履歴    : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
    '************************************************************************
    %>
    function afLoadSelect_<% cwStr(xId_SelectBox) %>() {
        <%' セレクトボックスではない場合は処理を抜ける %>
        if (!cfIsSelectBox("<% cwStr(xId_SelectBox) %>")) {
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：'<% cwStr(xId_SelectBox) %>'がセレクトボックスでありません");
            <% End If %>
            return;
        }
	
        <%' ロード中の場合処理を抜ける %>
        if (<% cwStr(xAg_LoadFlag) %>) { return; }
        <% cwStr(xAg_LoadFlag) %> = true;
	
        <%' セレクトボックス無効化 %>
        <% cwStr(xAg_DisabledFlag) %> = $("#<% cwStr(xId_SelectBox) %>").prop("disabled");
        $("#<% cwStr(xId_SelectBox) %>").prop("disabled", true);
	
        <%' 選択銀行CD取得（企業選択(シングルセレクト)が存在する場合） %>
        var xSelGinkoCd = "0";
        if (<% cwStr(xAg_idGinkoSelect) %> != "" && cfIsSingleSelectBox(<% cwStr(xAg_idGinkoSelect) %>)) {
            xSelGinkoCd = $("#" + <% cwStr(xAg_idGinkoSelect) %>).val();
        }
        <%' Ajax処理実施 %>
        $.ajaxSetup({timeout:<% cwStr(X_CON_AJAX_TIMEOUT) %>, type:"POST"});
        $("#<% cwStr(xId_SelectBox) %>").load
            (  "../gmf110/bankBranchSelect_ajax.asp"
              , { strSelectId				: "<% cwStr(xId_SelectBox) %>"
                , lngSelGinkoCd				: xSelGinkoCd
                , lngFlgNoSelect			: <% cwStr(xAg_FlagNoSelect) %>
                , blnDebugMode				: "<% cwStr(vblnDebugMode) %>"
                , intDefaultDBConnection	: "<% cwStr(agintDefaultDBConnection) %>"
              }
              , function(text, status) {afLoadSelect_<% cwStr(xId_SelectBox) %>_CallBack(text, status);}
            );
    }
        function afLoadSelect_<% cwStr(xId_SelectBox) %>_CallBack(text, status) {
        <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
        Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
        %>
        <%' 銀行マスタが削除されていないかチェック(初期表示時のみ)%>
        if (xInitFlagForGinkoCheck){
            ajGinkoChk()
            xInitFlagForGinkoCheck = false;
        }
    }
    //-->
</script>
<%
End Sub
%>
