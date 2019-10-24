<!-- blank_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : blank_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************


Sub asCreateJavascriptHtml_Blank()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Blank() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------

    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
    End If
%>

<script type="text/javascript">

<%
'******
'*----- モジュールグローバル変数の宣言
    '文字数をカウント(全角は2文字)
    Call csFuncChkLength()
    'コードチェック(数字のみ許可)
    Call csFuncIsCode()
'******
%>
var apBlankParameter;
var apBlankMeisaiParameter;

<%
'******
'*----- 画面ロード時の初期処理
'******
%>

$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apBlankParameter = cfCreateParameterObj("frmBlank");
    apBlankParameter.addCookieDef("intDisplayCount");
    apBlankMeisaiParameter = cfCreateParameterObj();

    <%'表示初期化処理 '%>
    asInitialize(false);

})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmBlank.reset();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    <%'表示制御 '%>
    
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdCategory]").show();
        $("img[name=imgCmdComment]").show();
        $("img[name=imgCmdDescription]").show();
        $("img[name=imgCmdAchievements]").show();
        $("img[name=imgCmdUpdate]").show();
        
        $("img[name=imgBtnSearchLayer]").hide();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}



</script>
<%
End Sub
%>
