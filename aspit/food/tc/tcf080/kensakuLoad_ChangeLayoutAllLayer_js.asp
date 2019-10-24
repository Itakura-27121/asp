<%
'************************************************************************
'*  ファイル名  : kensakuLoad_ChangeLayoutAllLayer_js.asp
'*  機能概要    : レイアウト一括変更レイヤ関連のJavaScript関数（暫定版）
'*  備考        : このファイルはkensaku_js.aspにINCLUDEされる
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>


<script type="text/javascript">
<!--

<%'編集フラグ'%>
var apblnChangeLayoutAllLayerModified;

$(function(){

    //変更元レイアウト変更時
    $(document).on('change', '#lngChangeLayoutAllLayer_LayoutMoto', asGetCount_ChangeLayoutAllLayer);

    //一括変更ボタン押下時
    $(document).on('click', '#imgChangeLayoutAllLayer_AllChange', function() {

        <%'入力値を検証する '%>
        if (!afValidateInput_ChangeLayoutAllLayer()) {
            return;
        }

        //確認メッセージ
        var xLayout_moto = $("#lngChangeLayoutAllLayer_LayoutMoto option:selected").text();
        var xLayout_saki = $("#lngChangeLayoutAllLayer_LayoutSaki option:selected").text();

        if (!confirm("「" + xLayout_moto + "」で作成されている調理工程表全てを「" + xLayout_saki + "」に一括変更します。よろしいですか？\n※公開済み調理工程表も一括変更対象となります。")) {
            return;
        }
            
        <%'一括変更 '%>
        asUpdate_ChangeLayoutAllLayer();
    });


    <%
    '---------------------------------------------------'
    ' 編集フラグの有効可                                '
    '---------------------------------------------------'
    %>
    $(document).on("change", "#lngChangeLayoutAllLayer_LayoutSaki", function(){
        if ($("#lngChangeLayoutAllLayer_LayoutSaki").val()  == "0") {
            apblnChangeLayoutAllLayerModified = false;
        }else{
            apblnChangeLayoutAllLayerModified = true;
        }
    });

})

<%'
'************************************************************************
'*  JS関数名    : asOpen_ChangeLayoutAllLayer
'*  機能概要    : レイアウト一括変更レイヤの表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>
function asOpen_ChangeLayoutAllLayer() {

    if ($("#divMeisai").css("display") != "none" && $("#divMeisai").html().trim()) {
        <%'明細Divを非表示'%>
        $("#divMeisai").hide();
    }

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpen_ChangeLayoutAllLayer")

    <%' レイヤDivをクリア '%>
    $("#divChangeLayoutAllLayer_Main").html("");
    $("#divChangeLayoutAllLayer_Message").html("");


    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divChangeLayoutAllLayer_Main"
        ,name       : "asOpen_ChangeLayoutAllLayer"
        ,url        : "../tcf080/kensakuLoad_ChangeLayoutAllLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidChangeLayoutAllLayer_Result").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                apblnChangeLayoutAllLayerModified = false;
                break;
            case <% cwStr(P_CON_RESULT_CODE_KOTEIHYO_NONE) %>:
                <%' マスタデータなし '%>
                $("#divChangeLayoutAllLayer_Message").html("<% Response.Write afGetMessage(P_CON_RESULT_CODE_KOTEIHYO_NONE) %>");
                $("#divChangeLayoutAllLayer_MessageBlock").show();
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                $("#divChangeLayoutAllLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                $("#divChangeLayoutAllLayer_MessageBlock").show();
                break;
            default:
               <%' エラー '%>
               $("#divChangeLayoutAllLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
               $("#divChangeLayoutAllLayer_MessageBlock").show();
                break;
            }
            asShowLayer("divChangeLayoutAllLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}
<%
'************************************************************************
'*  JS関数名    : asGetCount_ChangeLayoutAllLayer
'*  機能概要    : 変更元レイアウト変更時(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>
function asGetCount_ChangeLayoutAllLayer() {

    <%' 対象調理工程表件数Divをクリア '%>
    $("#idChangeLayoutAllLayer_TaishoChouriCnt").html("");

    //変更元レイアウトが選択なしの場合は処理を抜ける
    if ($("#lngChangeLayoutAllLayer_LayoutMoto").val()  == "0") {
        return;
    }

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName          : $("#strLogName").val()
        ,lngLayoutMotoCd    : $("#lngChangeLayoutAllLayer_LayoutMoto").val() 
    };


    csAspitAjaxJSON({
        name       : "asGetCount_ChangeLayoutAllLayer"
        ,url        : "../tcf080/kensakuLoad_ChangeLayoutAllLayerAjax_getCount.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理

            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                //成功：取得件数を表示
                $("#idChangeLayoutAllLayer_TaishoChouriCnt").html(json.strResultMessage);
                $("#hidChangeLayoutAllLayer_TaishoChouriCnt").val(json.lngChouriKouteiCount);
            }else{
                //エラー
                $("#divChangeLayoutAllLayer_Message").html(json.strResultMessage);
                $("#divChangeLayoutAllLayer_MessageBlock").show();
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#divChangeLayoutAllLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#divChangeLayoutAllLayer_MessageBlock").show();
        }
    });

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_ChangeLayoutAllLayer
'*  機能概要    : 入力検索条件を検証する(レイアウト一括変更レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>
function afValidateInput_ChangeLayoutAllLayer() {

    var $xObj;
    $xObj = $("#lngChangeLayoutAllLayer_LayoutMoto");
    if ($xObj.val() == "0") {
        alert("変更元レイアウトを選択してください。");
        $xObj.focus();
        return false;
    }

    $xObj = $("#lngChangeLayoutAllLayer_LayoutSaki");
    if ($xObj.val() == "0") {
        alert("変更先レイアウトを選択してください。");
        $xObj.focus();
        return false;
    }

    $xObj = $("#lngChangeLayoutAllLayer_LayoutSaki");
    if ($("#lngChangeLayoutAllLayer_LayoutMoto").val() == $xObj.val()) {
        alert("変更元レイアウトと変更先レイアウトが同じです。");
        $xObj.focus();
        return false;
    }

    $xObj = $("#hidChangeLayoutAllLayer_TaishoChouriCnt");
    if ($xObj.val() == "0") {
        alert("一括変更対象となる調理工程表が存在しません。");
        $xObj.focus();
        return false;
    }

    return true;
}
<%'
'************************************************************************
'*  JS関数名    : asUpdate_ChangeLayoutAllLayer
'*  機能概要    : 一括変更処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>
function asUpdate_ChangeLayoutAllLayer() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName          : $("#strLogName").val()
        ,lngLayoutMotoCd    : $("#lngChangeLayoutAllLayer_LayoutMoto").val() 
        ,lngLayoutSakiCd    : $("#lngChangeLayoutAllLayer_LayoutSaki").val() 
    };

    asDebugShowMap(xDataMap, "asUpdate_ChangeLayoutAllLayer");

    csAspitAjaxJSON({
        name       : "asUpdate_ChangeLayoutAllLayer"
        ,url        : "../tcf080/kensakuLoad_ChangeLayoutAllLayerAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divChangeLayoutAllLayer_Main").html("");
            }

            $("#divChangeLayoutAllLayer_Message").html(json.strResultMessage);
            $("#divChangeLayoutAllLayer_MessageBlock").show();

        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#divChangeLayoutAllLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#divChangeLayoutAllLayer_MessageBlock").show();

        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
            apblnChangeLayoutAllLayerModified = false;
        }
    });
}
// -->
</script>

