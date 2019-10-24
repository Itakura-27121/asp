<%
'************************************************************************
'*  ファイル名  : kensakuLoad_ChoiceLayoutLayer_js.asp
'*  機能概要    : レイアウト選択レイヤ関連のJavaScript関数
'*  備考        : このファイルはkensaku_js.aspにINCLUDEされる
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
%>

<script type="text/javascript">
<!--

$(function(){

    //『続行ボタン』押下時
    $(document).on('click', '#imgChoiceLayout_Continue', function() {
        <%'調理工程表作成画面をポップアップ表示 '%>
        asOpenPopupTCF090_ChoiceLayoutLayer(false);
    });

    //『調理工程表作成ボタン』、『レイアウトを変更して編集ボタン』押下時
    $(document).on('click', '#imgChoiceLayout_Create, #imgChoiceLayout_Change', function() {

        <%'入力値を検証する '%>
        var $xObj = $("#lngChoiceLayout_Layout");
        if ($xObj.val() == "0") {
            alert("調理工程表レイアウトを選択してください。");
            csFocus($xObj);
            return;
        }
        if ($xObj.val() == $("#hidChoiceLayoutLayer_lngCurrentLayoutCd").val()) {
            alert("変更元レイアウトと変更先レイアウトが同じです。");
            csFocus($xObj);
            return;
        }

        <%'調理工程表作成画面をポップアップ表示 '%>
        asOpenPopupTCF090_ChoiceLayoutLayer(true);
    });  
});

<%'
'************************************************************************
'*  JS関数名    : asOpen_ChoiceLayoutLayer
'*  機能概要    : レイアウト選択レイヤの表示(ajax)
'*  引数        : vParameterMap : 以下の要素を持つオブジェクト
'*              :   {strChouriKouteihyoId : 調理工程表ID
'*              :   ,lngChouriKouteiKubun : 調理工程区分(1:半製品食材、2:業態メニュー、3:店舗メニュー)
'*              :   ,lngTenpoGyotaiCd     : 店舗業態CD
'*              :   ,strTenpoGyotaiName   : 店舗業態名称
'*              :   ,lngNewOldKubun       : 新旧区分(0:現、2:新)
'*              :   ,strMenuCd            : ﾒﾆｭｰ半製品食材CD
'*              :   }
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
%>
function asOpen_ChoiceLayoutLayer(vParameterMap) {

    if (vParameterMap.lngChouriKouteiKubun ==<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>) {
        if (!vParameterMap
         || !vParameterMap.strChouriKouteihyoId
         || (vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %> && vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_GYOTAI) %> && vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_TENPO) %>)
         || (vParameterMap.lngNewOldKubun != <% cwStr(P_CON_NEWOLD_KBN_OLD) %> && vParameterMap.lngNewOldKubun != <% cwStr(P_CON_NEWOLD_KBN_NEW) %>)
         || !vParameterMap.strMenuCd) {
            alert("情報の取得に失敗しました。調理工程表一覧画面から検索しなおしてください。");
            return;
        }
    }else{
        if (!vParameterMap
         || !vParameterMap.strChouriKouteihyoId
         || (vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %> && vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_GYOTAI) %> && vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_TENPO) %>)
         || !vParameterMap.lngTenpoGyotaiCd
         || !vParameterMap.strTenpoGyotaiName
         || (vParameterMap.lngNewOldKubun != <% cwStr(P_CON_NEWOLD_KBN_OLD) %> && vParameterMap.lngNewOldKubun != <% cwStr(P_CON_NEWOLD_KBN_NEW) %>)
         || !vParameterMap.strMenuCd) {
            alert("情報の取得に失敗しました。調理工程表一覧画面から検索しなおしてください。");
            return;
        }
    }

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <%'パラメータ取得 '%>
    var xDataMap = vParameterMap;
    xDataMap["strLogName"]         = $("#strLogName").val();
    xDataMap["strTenpoGyotaiName"] = afAjaxSearch_EscapeSJIS(xDataMap["strTenpoGyotaiName"]);

    asDebugShowMap(xDataMap, "asOpen_ChoiceLayoutLayer")

    <%' レイヤ明細Divをクリア '%>
    $("#divChoiceLayoutLayer_Main").html("");
    $("#divChoiceLayoutLayer_Message").html("");


    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divChoiceLayoutLayer_Main"
        ,name       : "asOpen_ChoiceLayoutLayer"
        ,url        : "../tcf080/kensakuLoad_ChoiceLayoutLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidChoiceLayoutLayer_Result").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                break;

            case <% cwStr(P_CON_RESULT_CODE_KOTEIHYO_NONE) %>:
                <%' 調理工程表レイアウトマスデータなし '%>
                $("#divChoiceLayoutLayer_Message").html("<% Response.Write afGetMessage(P_CON_RESULT_CODE_KOTEIHYO_NONE) %>");
                $("#divChoiceLayoutLayer_MessageBlock").show();
                break;

            case <% cwStr(P_CON_RESULT_CODE_OTHER_DEL) %>:
                <%' 他ユーザによるデータ削除 '%>
                $("#divChoiceLayoutLayer_Message").html("<% Response.Write afGetMessage(P_CON_RESULT_CODE_OTHER_DEL) %>");
                $("#divChoiceLayoutLayer_MessageBlock").show();
                break;            

            case <% cwStr(P_CON_RESULT_CODE_KOTEIHYO_EXIST) %>:
                <%' 調理工程表に該当データあり '%>
                $("#divChoiceLayoutLayer_Message").html("<% Response.Write afGetMessage(P_CON_RESULT_CODE_KOTEIHYO_EXIST) %>");
                $("#divChoiceLayoutLayer_MessageBlock").show();
                break;

            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                $("#divChoiceLayoutLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                $("#divChoiceLayoutLayer_MessageBlock").show();
                break;

            default:
                <%' エラー '%>
                $("#divChoiceLayoutLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                $("#divChoiceLayoutLayer_MessageBlock").show();
                break;
            }
            asShowLayer("divChoiceLayoutLayer");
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

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupTCF090_ChoiceLayoutLayer
'*  機能概要    : レイアウト選択レイヤのTCF090ポップアップ表示処理
'*  引数        : vLayoutSelect：true:レイアウト選択あり、false:レイアウト選択なし
'*  備考        : 
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'*              : Rev 17.3.14  No.16_059 レシピPJ(調理工程表) asWindowPopupTCF090を導入 by 吉村
'************************************************************************
%>
function asOpenPopupTCF090_ChoiceLayoutLayer(vLayoutSelect) {
    <%'TCF090用のウィンドウOpen'%>
    if (!afWindowPopupTCF090()) {
        return;
    }

    //画面の調理工程表レイアウト選択値をセット
    if (vLayoutSelect) {
        frmChoiceLayoutLayer_TCF090.layoutcode.value = $("#lngChoiceLayout_Layout").val();
    }

    frmChoiceLayoutLayer_TCF090.hidStartMode.value = 2;
    frmChoiceLayoutLayer_TCF090.submit();
    cfClosePopup();

}
// -->
</script>

