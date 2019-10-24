<!-- meisai_ajax_serch_js.asp -->

<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Settei()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai()
'*  機能概要    :
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
%>

<script type="text/javascript">
<!--

<%
'************************************************************************
'*  JS関数名    : asMastaUpdate
'*  機能概要    : マスタ更新実行(ajax)
'*  引数        : なし
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
%>
function asMastaUpdate() {
    
    var vMode;
    if($("input[name=rdoUnit]:checked").val() == "<%= P_CON_UNIT_GYOTAI %>"){
        vMode = "<%= P_CON_UNIT_GYOTAI %>";
    }else{
        vMode = "<%= P_CON_UNIT_TENPO %>";
    }
    
    // 明細Divをクリア
    $("#divMeisai").hide();
    // ajaxWait画像を表示
    afAjaxWaitShow();
    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    if (vMode == "<%= P_CON_UNIT_GYOTAI %>"){
        //■「業態」の場合
        var xDataMap = {
              lngLogonKigyoCd       : "<% = aplngLogonKigyoCd %>"
            , intKigyo              : $("#idKigyoSelector" ).val()
            , intGyotai             : $("#idGyotaiSelector" ).val()
            , intHacchuGyotai       : $("#idHacchuBunruiGyotaiSelector" ).val()
            , intHacchuTenpo        : $("#idHacchuBunruiTenpoSelector" ).val()
            , intMode               : vMode
            , hidCreateDate         : $("#hidTime").val()
            , intUnit               : $("input[name=rdoUnit]:checked").val()
        }
    } else {
        //■「店舗」の場合
        var xDataMap = {
              lngLogonKigyoCd       : "<% = aplngLogonKigyoCd %>"
            , intKigyo              : $("#idKigyoSelector" ).val()
            , intTenpo              : $("#idTenpoSelector" ).val()
            , intHacchuGyotai       : $("#idHacchuBunruiGyotaiSelector" ).val()
            , intHacchuTenpo        : $("#idHacchuBunruiTenpoSelector" ).val()
            , intMode               : vMode
            , hidCreateDate         : $("#hidTime").val()
            , intUnit               : $("input[name=rdoUnit]:checked").val()
        }
    }
    
    asDebugShowMap(xDataMap)
    
    $("#divMeisai").load
        (  "meisai_ajax_update.asp"
          , xDataMap
          , function(text, status) {asMastUpdate_CallBack(text, status);}
        );
    
}
<%
'************************************************************************--------------------------------------------------
'*  JS関数名    : asMastUpdate_CallBack
'*  機能概要    : コールバック(明細)
'*  引数        : text
'*              : status
'*              : mode
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************---------------------------------------------------
%>
function asMastUpdate_CallBack(text, status,mode) {
    
    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
    if (status == "success") {
        switch (text) {
        case 'err': // エラー
            afShowMessage("<%= MSG_ERR001%>");
            break;
        case 'data_none':   // 検索データ無し
            afShowMessage("<%= MSG_INF007%>");
            break;
        default:    // 正常終了
            // 明細Divを表示化
            $("#divMeisai").show();
            
            //コマンドボタン変更（複写⇒更新）
            $("img[name=imgCmdCopy]").css("display", "none");
            $("img[name=imgCmdUpdate]").css("display", "block");
            break;
        }
    } else {
        // ajaxエラー
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        // エラー内容をHTML表示
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
    }
    // 検索条件入力部非表示化
    asSetKensakuDisplay(0);
    
    //ボタンの表示切替
    if(mode == 2){
        $("#idNoCheakSelect").show();
        $("#idCheakSelect").hide();
    }
    else if(mode == 3){
        $("#idNoCheakSelect").hide();
        $("#idCheakSelect").show();
    }
    
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  Javascript関数名: asColorInsert
'*  機能概要        : 表示色登録
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 13.9.11  新規作成 by 原田
'************************************************************************
%>
function asColorInsert() {
    
    var xId      = $("#hidLayerSetColor").val();
    var xColorId = $("input[name=rdoColor]:checked").val()
    var xColorCd = $("#idColorL_"+xColorId).css("background-color");
    
    //選択した色IDをhiddenに登録
    $("#hidColor_"+ xId).val(xColorId);
    
    //選択した色を選択レコードのセルに反映
    $("#idBackColor_"+ xId).css("background-color", xColorCd);
    
    if(xColorId == 0){
        if($("#hidGrayFlg_"+ xId).val() == 1){
            $("#idBackColor_"+ xId).css("background-color","DarkGray");
        } else {
            $("#idBackColor_"+ xId).addClass("cell_field");
        }
    } else {
        $("#idBackColor_"+ xId).removeClass();
        $("#idBackColor_"+ xId).css("background-color",xColorCd);
        $("#idBackColor_"+ xId).css("border","1px solid lightgray");
    }
    
    cfClosePopup();
}

<%
'************************************************************************
'*  JS関数名    : afShowColorLayer
'*  機能概要    : 色設定レイヤー表示
'*  引数        : xBgColor : 選択色
'*  引数        : xId :      選択レコード
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
%>
function afShowColorLayer(xId){
    
    var xColorCd;
    var xhid;
    
    xhid = $("#hidColor_"+xId).val();
    
    
    //選択したボタンの背景色によって初期表示(※選択色がなければ「選択なし」）
    $("#idColorS_"+xhid).attr("checked", true);
    
    var xValue = $("input[name=rdoColor]:checked").val();
    
    if(xValue == 0){
        $("#idImage_Field1").removeClass();
        $("#idImage_Field1").addClass("cell_ImageField_none");
    } else {
        xColorCd = $("#idColorL_"+xValue).css("background-color");
        $("#idImage_Field1").removeClass();
        $("#idImage_Field1").css("background-color",xColorCd);
    }
    
    //選択レコードを記憶
    $("#hidLayerSetColor").val(xId);
    
    //レイヤー表示
    afShowLayer('idColorSetLayer');
}

<%
'************************************************************************
'*  JS関数名    : asChangeColor
'*  機能概要    : 色指定。表示イメージの変更
'*  引数        : xColor : 選択された色コード
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
%>
function asChangeColor(xColor){
    
    if(xColor == 0){
        $("#idImage_Field1").addClass("cell_ImageField_none");
    } else {
        $("#idImage_Field1").removeClass();
        $("#idImage_Field1").css("padding", "5px");
        $("#idImage_Field1").css("background-color",xColor);
    }
}

<%
'************************************************************************
'*  JS関数名    : asSetEndDate
'*  機能概要    : 取扱終了日の設定
'*  引数        : vObj : 押下ボタンオブジェクト
'*              : vIdx : INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asSetEndDate(vObj, vIdx) {
    var xstrDate = "9999/99/99";
    var $xDateY,  $xDateM, $xDateD;
    switch (vObj.name) {
    case "imgSettingEndDate_Hacchu_Set":
        $xDateY = $("#dateMeisaiDate_Y");
        $xDateM = $("#dateMeisaiDate_M");
        $xDateD = $("#dateMeisaiDate_D");
        break;
    case "imgLayerEndDate_Set":
    case "imgLayerEndDate_SetAll":
        $xDateY = $("#dateLayerEndDate_Y");
        $xDateM = $("#dateLayerEndDate_M");
        $xDateD = $("#dateLayerEndDate_D");
        break;
    }
    <%'取扱終了日：日付妥当性チェック'%>
    if (cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
        xstrDate = $xDateY.val() + "/" + $xDateM.val() + "/" + $xDateD.val();
    } else {
        return;
    }
    <%'設定処理'%>
    switch (vObj.name) {
    case "imgSettingEndDate_Hacchu_Set":
        $("#hidEndDate_" + vIdx).val(xstrDate);
        $("#lblEndDate_Hacchu_" + vIdx).text(xstrDate);
        $("#imgSettingEndDate_Hacchu_Set_" + vIdx).hide();
        $("#imgSettingEndDate_Hacchu_Clear_" + vIdx).show();
        break;
    case "imgLayerEndDate_Set":
        $("#dateLayerEndDate_" + vIdx).val(xstrDate);
        $("#lblLayerEndDate_" + vIdx).text(xstrDate);
        $("#imgLayerEndDate_Set_" + vIdx).hide();
        $("#imgLayerEndDate_Clear_" + vIdx).show();
        break;
    case "imgLayerEndDate_SetAll":
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
            if ($("#dateLayerEndDate_" + xIdx).val() === "") {
                $("#dateLayerEndDate_" + xIdx).val(xstrDate);
                $("#lblLayerEndDate_" + xIdx).text(xstrDate);
                $("#imgLayerEndDate_Set_" + xIdx).hide();
                $("#imgLayerEndDate_Clear_" + xIdx).show();
            }
        }
        break;
    }
}
<%
'************************************************************************
'*  JS関数名    : asClearEndDate
'*  機能概要    : 取扱終了日のクリア
'*  引数        : vObj : 押下ボタンオブジェクト
'*              : vIdx : INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asClearEndDate(vObj, vIdx) {
    if (!confirm("設定された日付をクリアしてよいですか？")) return;
    switch (vObj.name) {
    case "imgSettingEndDate_Hacchu_Clear":
        $("#hidEndDate_" + vIdx).val("");
        $("#lblEndDate_Hacchu_" + vIdx).text("");
        $("#imgSettingEndDate_Hacchu_Set_" + vIdx).show();
        $("#imgSettingEndDate_Hacchu_Clear_" + vIdx).hide();
        break;
    case "imgLayerEndDate_Clear":
        $("#dateLayerEndDate_" + vIdx).val("");
        $("#lblLayerEndDate_" + vIdx).text("");
        $("#imgLayerEndDate_Set_" + vIdx).show();
        $("#imgLayerEndDate_Clear_" + vIdx).hide();
        break;
    }
}
<%
'************************************************************************
'*  JS関数名    : asShowLayerEndDate
'*  機能概要    : 取扱終了日・個別設定レイヤの表示
'*  引数        : vObj : 押下ボタンオブジェクト
'*              : vIdx : INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'************************************************************************
%>
function asShowLayerEndDate(vObj, vIdx) {
    <%' 個別設定レイヤを非表示 '%>
    $("#idEndDateLayer").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
          strLogName    : "<% = apstrLogName %>"
        , strMode       : "ShowLayer"
        , intIdx        : vIdx
        , strCreateDate : $("#hidTime").val()
        , strShokuzaiCd : $("#hidMeisaiMain_ShokuzaiCd_" + vIdx).val()
        , lngUnit       : $("#hidUnit").val()
    };
    asDebugShowMap(xDataMap, "asShowLayerEndDate")
    <%'レイヤ明細Divをクリア '%>
    $("#idEndDateLayerMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    $("#idEndDateLayerMeisai").load
        (  "../tmf260/meisai_EndDate_layer_ajax.asp"
          , xDataMap
          , function(text, status) {asShowLayerEndDate_CallBack(text, status);}
        );
}
function asShowLayerEndDate_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        <%' レイヤーを表示 '%>
        afShowLayer("idEndDateLayer");
        $("#dateLayerEndDate_Y, #dateLayerEndDate_M, #dateLayerEndDate_D").change(apLayerEndDate.setWeekName);
        apLayerEndDate.setWeekName();
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            window.console.log(text);
        }
    }
    <%'ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asEndDateLayer_TempSave
'*  機能概要    : 一時保存ボタンの処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asEndDateLayer_TempSave() {
    var xintIdx = $("#intIdx").val();
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
          strLogName    : "<% = apstrLogName %>"
        , strMode       : "TempSave"
        , intIdx        : xintIdx
        , strCreateDate : $("#hidTime").val()
        , strShokuzaiCd : $("#hidMeisaiMain_ShokuzaiCd_" + xintIdx).val()
        , lngRecordCnt  : xlngRecordCnt
    };
    for (var xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
        xDataMap["intTenpoCode_" + xIdx] = $("#intLayerTenpoCd_" + xIdx).val();
        xDataMap["dateEndDate_" + xIdx] = $("#dateLayerEndDate_" + xIdx).val();
    }
    asDebugShowMap(xDataMap, "asEndDateLayer_TempSave")
    <%'レイヤ明細Divをクリア '%>
    $("#idEndDateLayerMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    $("#idEndDateLayerMeisai").load
        (  "../tmf260/meisai_EndDate_layer_ajax.asp"
          , xDataMap
          , function(text, status) {asEndDateLayer_TempSave_CallBack(text, status);}
        );
}

function asEndDateLayer_TempSave_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        $("#lblEndDate_Hacchu_" + $("#intIdx").val()).text($("#strEndDateText").val());
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            window.console.log(text);
        }
    }
    <%'ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asMeisaiAllCheck
'*  機能概要    : 明細のチェックボックスを全てON or 全てOFF
'*  引数        : vFlg(true:全選択 false:全選択解除）
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
%>
function asMeisaiAllCheck(vFlg){
    if(vFlg == true){
        for(i=0; i < $("input[name=hidRcdCnt]").val(); i++){
            if ($("#chkSelection_" + i).is(':disabled') == false){
                $("#chkSelection_" + i).attr("checked", true);
            }
        }
    }
    else{
        for(i=0; i < $("input[name=hidRcdCnt]").val(); i++){
            if ($("#chkSelection_" + i).is(':disabled') == false){
                $("#chkSelection_" + i).attr("checked", false);
            }
        }
    }
}

// -->
</script>
<%
End Sub
%>

