<!-- ouen_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: ouen_js.asp
'*  機能概要　　　: 応援入力JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.1.5 新規作成 by 西野
'*                : Rev 15.6.8 応援交通費対応 by 田中
'*  更新履歴　　  : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 新規作成 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*                : Rev 17.10.10【保守対応】応援時間の重複チェック不具合対応 by 末永
'************************************************************************
%>

<%
Sub asOuenJavaScript()
'************************************************************************
'*  関数名　　　  : Sub asJavaScript()
'*  機能概要　　  : 応援入力画面のJavaScript作成
'*  引数　　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　　: Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*                : Rev 17.10.10【保守対応】応援時間の重複チェック不具合対応 by 末永
'************************************************************************

%>
<script type="text/javascript" language="JavaScript">
<!--
    history.forward();

    //=======================================================================
    //  機能概要　　  : 初期表示 
    //=======================================================================
    $(function () {

        //応援ﾃﾞｰﾀが1件も無い場合、新規行を追加
        if (frmOuenNyuryoku.hidRowIndex.value == 0) {
            asAddRow();
        }
    })

    //=======================================================================
    //  機能概要　　  : 交通費のﾛｽﾄﾌｫｰｶｽ時処理 
    //=======================================================================
    function asOnblurTravelCost(xIdx) {

        if ($("#txtMoney_" + xIdx).val() == 0) { $("#txtMoney_" + xIdx).val("0"); }
        cfTextFormatNumber($("#txtMoney_" + xIdx).get()[0], 5, 0, 1, true);
        //$("#txtMoney_" + xIdx).select();
        //$("#txtMoney_" + xIdx).focus();

    }

    //=======================================================================
    //  機能概要　　  : 交通費のｵﾝﾌｫｰｶｽ時処理 
    //=======================================================================
    function asOnfocusTravelCost(xIdx) {
        var xTmp = cfChgStrToNum($("#txtMoney_" + xIdx).val());
        if (xTmp != null) {
            $("#txtMoney_" + xIdx).val(xTmp);
        }
        if (isNaN(xTmp)) {
            $("#txtMoney_" + xIdx).val(0);
        }
    }

    //=======================================================================
    //  機能概要　　  : 交通費のｾｯﾄ処理(応援店舗切替時) 
    //  更新履歴      : Rev 15.6.8 新規作成　応援交通費対応 by 田中
    //  　　　　      : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 新規作成 by 江崎
    //=======================================================================
    function asOnChangeOuenTenpo() {
        var xRowIndex = $("#hidRowIndex").val();
        var xRowIndexOuen = $("#hidRowIndexOuen").val();
        var xMeisaiIndex = $("#hidMeisaiIndex").val();
        var xClearOnOff = $("#hidClearOnOff").val();
        var xProcID = $("#hidProcID").val();
        var xTenpoArray = new Array();
        var xBushoArray = new Array();
        var xStartArray = new Array();
        var xEndArray = new Array();
        var xMoneyArray = new Array();
        var xShiharaiArray = new Array();
        var xTenpoBeforeArray = new Array();
        var xMoneyBeforeArray = new Array();
        var xJitenKotuhiArray = new Array();

        var xIdx;

        // 選択店舗CD取得
        for (xIdx = 0; xIdx < xRowIndexOuen; xIdx++) {
            xTenpoArray.push($("#selTenpo_" + xIdx).val());
            xBushoArray.push($("#selBusho_" + xIdx).val());
            xStartArray.push($("#txtStart_" + xIdx).val());
            xEndArray.push($("#txtEnd_" + xIdx).val());
            xShiharaiArray.push($("#hidrdoShiharai_" + xIdx).val());
            $("#txtMoney_" + xIdx).val($("#txtMoney_" + xIdx).val().replace(/,/g, ""));
            xMoneyArray.push($("#txtMoney_" + xIdx).val());
            xTenpoBeforeArray.push($("#hidTenpoCdBefore_" + xIdx).val());
            xMoneyBeforeArray.push($("#hidMoneyBefore_" + xIdx).val());
        }
        if ($("#hidJitenKotuhiFlg").val() == 1) {
            $("#txtJitenKotuhi").val($("#txtJitenKotuhi").val().replace(/,/g, ""));
            xJitenKotuhiArray.push($("#txtJitenKotuhi").val());
        }

        var xDataMap = {
              ShoriMode: 0
            , Control: 0
            , SessionId: $("#OuenSessionId").val()
            , CreateDate: $("#OuenCreateDate").val()
            , KigyoCd: $("#hidKigyoCd").val()
            , SyainCd: $("#hidOuenSyainCd").val()
            , SyainTenpoCd: $("#hidOuenShainTenpoCd").val()
            , SyainBusyoCd: $("#hidOuenShainBusyoCd").val()
            , YMD: $("#hidYMD").val()
			, RndSyukkin: $("#hidRndSyukkin").val()
			, RndTaikin: $("#hidRndTaikin").val()
            , RowIndex: xRowIndex
            , RowIndexOuen: xRowIndexOuen
            , MeisaiIndex: xMeisaiIndex
            , ClearOnOff: xClearOnOff
            , JitenKotuhiFlg: $("#hidJitenKotuhiFlg").val()
            , TenpoCd: xTenpoArray.join("\t")
            , BushoCd: xBushoArray.join("\t")
            , Start: xStartArray.join("\t")
            , End: xEndArray.join("\t")
            , Money: xMoneyArray.join("\t")
            , Shiharai: xShiharaiArray.join("\t")
            , TenpoCdBefore: xTenpoBeforeArray.join("\t")
            , MoneyBefore: xMoneyBeforeArray.join("\t")
            , JitenKotuhi: xJitenKotuhiArray.join("\t")
			, OnlyKigyoBusho: $("#idOnlyKigyoBusho").val()
        }
        // 応援入力画面読込み開始
        csAspitLoad({
            selector   : "#divOuenNyuryoku"
            ,name       : "asOnChangeOuenTenpo"
            ,url        : "../tbf050/ouen.asp"
            ,data       : xDataMap
            ,procid     : xProcID
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                $("#hidRowIndex").val($("#hidRowIndexOuen").val());
                $("#hidOuenShainTenpoCd").val($("#hidOuenShainTenpoCd").val());
                $("#hidOuenShainBusyoCd").val($("#hidOuenShainBusyoCd").val());
                $("#hidClearOnOff").val($("#hidClearOnOff").val());
            }
            , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            }
        });
    }

    //=======================================================================
    //  機能概要　　  : 自店交通費のﾛｽﾄﾌｫｰｶｽ時処理 
    //=======================================================================
    function asOnblurJitenTravelCost(xIdx) {
        if ($("#txtJitenKotuhi").val() == 0) { $("#txtJitenKotuhi").val("0"); }
            cfTextFormatNumber($("#txtJitenKotuhi").get()[0], 5, 0, 1, true);
    }

    //=======================================================================
    //  機能概要　　  : 自店交通費のｵﾝﾌｫｰｶｽ時処理 
    //=======================================================================
    function asOnfocusJitenTravelCost(xIdx) {
        var xTmp = cfChgStrToNum($("#txtJitenKotuhi").val());
        if (xTmp != null) {
            $("#txtJitenKotuhi").val(xTmp);
        }
        if (isNaN(xTmp)) {
            $("#txtJitenKotuhi").val(0);
        }
    }

    //=======================================================================
    //  機能概要　　  : ｸﾘｱ処理
    //  更新履歴      : Rev 15.6.8 応援交通費対応 by 田中
    //=======================================================================
    function asClear(xIdx) {

        $("#selTenpo_" + xIdx).val(0);
        $("#selBusho_" + xIdx).val(0);
        $("#txtStart_" + xIdx).val("");
        $("#txtEnd_" + xIdx).val("");
        $("#txtMoney_" + xIdx).val("0");
        $("#rdoShiharai0_" + xIdx).val(["0"]);
        $("#hidrdoShiharai_" + xIdx).val(["0"]);
        $("#hidTenpoCdBefore_" + xIdx).val(0);
        $("#hidClearOnOff").val("1");

    }

    //=======================================================================
    //  機能概要　　  : 行追加処理(追加する行のdummyNoを行数を置き換えて、htmlを書き出す)
    //  更新履歴      : Rev 15.6.8 応援交通費対応 by 田中
    //=======================================================================
    function asAddRow() {
        var xAddCount = $("#hidRowIndex").val();
        var xOuenCount = $("#hidRowIndexOuen").val();

        //$("#tbodyOuen").html($("#tbodyOuen").html() + $("#tbodyNew").html().replace(/dummyNo/g,xAddCount));
        if (xAddCount == 0) {
            if (xOuenCount > 0) {
                return
            }
        }
        $("#tbodyOuen").append($("#tbodyNew").html().replace(/dummyNo/g, xAddCount));
        $("#hidRowIndexOuen").val($("#hidRowIndex").val() - 0 + 1);
        $("#hidRowIndex").val($("#hidRowIndex").val() - 0 + 1);
    }

    //=======================================================================
    //  機能概要　　  : 更新前ﾁｪｯｸ
    //  更新履歴      : Rev 15.6.8 応援交通費対応 by 田中
    //=======================================================================
    function afOuenCheck() {
        var xConvertKbnArray = new Array();
        var xIdx;
        var xIdx1;
        var xIdx2;

        for (xIdx = 0; xIdx < $("#hidRowIndex").val() ; xIdx++) {

            //所属店舗・所属部署への応援ﾃﾞｰﾀは省く
            if ($("#selTenpo_" + xIdx).val() == $("#hidOuenShainTenpoCd").val() && $("#selBusho_" + xIdx).val() == $("#hidOuenShainBusyoCd").val()) {
                alert("所属店舗、所属部署への応援ﾃﾞｰﾀ登録はできません。");
                $("#selTenpo_" + xIdx).focus();
                return false;
            }

            //自店交通費の数値ﾁｪｯｸ
            if ($("#hidJitenKotuhiFlg").val() == 1) {
                asOnfocusJitenTravelCost(xIdx);
                if (!cfValidateIsNumeric2_ById("txtJitenKotuhi", 5, 0)) {
                    $("#txtJitenKotuhi").select();
                    $("#txtJitenKotuhi").focus();
                    return false;
                }
                if ($("#txtJitenKotuhi").val() < 0) {
                    alert(MSG_ERR003_1);
                    $("#txtJitenKotuhi").select();
                    $("#txtJitenKotuhi").focus();
                    return false;
                }
                asOnblurJitenTravelCost(xIdx);
            }

            asOnfocusTravelCost(xIdx);

            if (!cfValidateIsNumeric2_ById("txtMoney_" + xIdx, 5, 0)) {
                $("#txtMoney_" + xIdx).select();
                $("#txtMoney_" + xIdx).focus();
                return false;
            }

            if ($("#txtMoney_" + xIdx).val() < 0) {
                alert(MSG_ERR003_1);
                $("#txtMoney_" + xIdx).select();
                $("#txtMoney_" + xIdx).focus();
                return false;
            }

            asOnblurTravelCost(xIdx);

            //必須情報が漏れていないかをﾁｪｯｸ
            if (($("#selTenpo_" + xIdx).val() == 0) && ($("#selBusho_" + xIdx).val() == 0) && ($("#txtStart_" + xIdx).val() == "") && ($("#txtEnd_" + xIdx).val() == "")) {
                if ($("#txtMoney_" + xIdx).val() != 0) {
                    alert(cfReplaceMessage(MSG_ERR001_1, "正しい応援情報"));
                    $("#selTenpo_" + xIdx).focus();
                    return false;
                }
            } else {
                if (($("#selTenpo_" + xIdx).val() == 0) || ($("#selBusho_" + xIdx).val() == 0) || ($("#txtStart_" + xIdx).val() == "") || ($("#txtEnd_" + xIdx).val() == "")) {
                    alert(cfReplaceMessage(MSG_ERR001_1, "正しい応援情報"));
                    //入力項目にﾌｫｰｶｽを移動
                    if ($("#selTenpo_" + xIdx).val() == 0) {
                        $("#selTenpo_" + xIdx).focus();
                    } else if ($("#selBusho_" + xIdx).val() == 0) {
                        $("#selBusho_" + xIdx).focus();
                    } else if ($("#txtStart_" + xIdx).val() == "") {
                        $("#txtStart_" + xIdx).focus();
                    } else {
                        $("#txtEnd_" + xIdx).focus();
                    }
                    return false;
                }
            }

        }

        //応援時間の重複ﾁｪｯｸ
        if ($("#hidRowIndex").val() > 1) {
            for (xIdx1 = 0; xIdx1 < $("#hidRowIndex").val() - 1 ; xIdx1++) {

                for (xIdx2 = xIdx1 + 1; xIdx2 < $("#hidRowIndex").val() ; xIdx2++) {
                    if (afCheckTime($("#txtStart_" + xIdx1).val(), $("#txtEnd_" + xIdx1).val(), $("#txtStart_" + xIdx2).val(), $("#txtEnd_" + xIdx2).val()) == false) {
                        alert("応援時間が重複しています。");
                        $("#txtStart_" + xIdx1).select();
                        $("#txtStart_" + xIdx1).focus();
                        return false;
                    }
                }
                xIdx2 = 1;
            }
        }

        //交通費加算区分判定
        if (($("#hidJitenKotuhiFlg").val() == 0)||($("#hidKotuhiKasanKubun").val() == 1)) {
            //保存処理へ
            return true;
        } else {
            //他店舗の応援ﾃﾞｰﾀの確認
            var xTatenpo;
            xTatenpo = 0;
            //応援ﾃﾞｰﾀ有無の確認
            var xOuenUmu;
            xOuenUmu = 0;
            for (xIdx = 0; xIdx < $("#hidRowIndex").val() ; xIdx++) {
                //選択店舗が所属店舗、選択無し以外に他店舗ﾃﾞｰﾀがあるかﾁｪｯｸ
                if ($("#selTenpo_" + xIdx).val() != 0 && ($("#selTenpo_" + xIdx).val() != $("#hidOuenShainTenpoCd").val())) {
                    xTatenpo = 1;
                }
                if (($("#selTenpo_" + xIdx).val() != 0) && ($("#selBusho_" + xIdx).val() !== 0) && ($("#txtStart_" + xIdx).val() != "") && ($("#txtEnd_" + xIdx).val() != "")) {
                    xOuenUmu = 1;
                }
            }
            //ｸﾘｱ押下で応援ﾃﾞｰﾀ無を設定
            if ($("#hidRowIndex").val() == "") {
                xOuenUmu = 1;
            }
            //交通費区分=1(日単位),2(日単位上限あり)はメッセージ表示
            if ($("#hidKotsuhiKubun").val() == "1" || $("#hidKotsuhiKubun").val() == "2") {
                //他店舗が1件でもあれば、ＭＳＧ表示
                if (xTatenpo == 1 && $("#txtJitenKotuhi").val().replace(/,/g, "") > 0) {
                    if (confirm("自店交通費をクリアしてもよろしいですか？")) {
                        $("#hidJitenKotuhi").val(0);
                        $("#hidJitenKotuhiClr").val(1);
                    }
                }else{
                    //応援データを追加した場合(自店舗はMSG不要)
                    if (xTatenpo != 0 && xTatenpo != 1 && xOuenUmu == 2 && $("#txtJitenKotuhi").val().replace(/,/g, "") > 0) {
                        if (confirm("自店交通費をクリアしてもよろしいですか？")) {
                            $("#hidJitenKotuhi").val(0);
                            $("#hidJitenKotuhiClr").val(1);
                        }
                    }
                }
                //応援ﾃﾞｰﾀ無且つ自店交通費=0
                if (xOuenUmu == 0 && $("#txtJitenKotuhi").val().replace(/,/g, "") == 0) {
                     alert("自店交通費をマスタからセットします");
                     $("#hidJitenKotuhiMst").val(1);
                }
            }
        }

        return true;
    }

    //=======================================================================
    //  機能概要　　  : 応援時間の重複ﾁｪｯｸ
    //  引数    　　  : 開始時間1,終了時間1,開始時間2,終了時間2
    //=======================================================================
    function afCheckTime(xTime1From, xTime1To, xTime2From, xTime2To) {
        var HH1 = 0;
        var HH2 = 0;

        //処理
        if (xTime1From == "" && xTime1To == "" && xTime2From == "" && xTime2To == "") {
            return true;
        }

        //開始時間 > 終了時間の場合、終了時間に + 24時間
        if (xTime1From > xTime1To) {
            HH1 = Number(xTime1To.substr(0, 2)) + 24;
            xTime1To = HH1 + xTime1To.substr(2, 3);
            if (xTime1From > xTime2To) {
                HH2 = Number(xTime2From.substr(0, 2)) + 24;
                xTime2From = HH2 + xTime2From.substr(2, 3);
                HH2 = Number(xTime2To.substr(0, 2)) + 24;
                xTime2To = HH2 + xTime2To.substr(2, 3);
            }
        }

        if (xTime2From > xTime2To) {
            HH2 = Number(xTime2To.substr(0, 2)) + 24;
            xTime2To = HH2 + xTime2To.substr(2, 3);
            if (xTime2From > xTime1To) {
                HH2 = Number(xTime1From.substr(0, 2)) + 24;
                xTime1From = HH2 + xTime1From.substr(2, 3);
                HH2 = Number(xTime1To.substr(0, 2)) + 24;
                xTime1To = HH2 + xTime1To.substr(2, 3);
            }
        }

        //応援時間の重複ﾁｪｯｸ
        //if ((xTime2From <= xTime1From && xTime1From <= xTime2To)||(xTime2From <= xTime1To && xTime1To <= xTime2To)||(xTime1From <= xTime2From && xTime2To <= xTime1To)){
        if ((xTime2From <= xTime1From && xTime1From < xTime2To) || (xTime2From < xTime1To && xTime1To < xTime2To) || (xTime1From <= xTime2From && xTime2To <= xTime1To)) {
            return false;
        }

    }

    //=======================================================================
    //  機能概要　　  : 保存処理
    //  更新履歴      : Rev 15.6.8 応援交通費対応 by 田中
    //  　　　　      : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 新規作成 by 江崎
    //	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
    //=======================================================================
    function asOuenUpdate() {

        var xRowIndex = $("#hidRowIndex").val();
        var xRowIndexOuen = $("#hidRowIndexOuen").val();
        var xMeisaiIndex = $("#hidMeisaiIndex").val();
        var xProcID = $("#hidProcID").val();
        var xTargetCount = 0;
        var xTenpoArray = new Array();
        var xBushoArray = new Array();
        var xStartArray = new Array();
        var xEndArray = new Array();
        var xMoneyArray = new Array();
        var xJitenKotuhiArray = new Array();
        var xJitenKotuhiBeforeArray = new Array();
        var xShiharaiArray = new Array();
        var xIdx;
        var xTatenpo;
        xTatenpo = 0;

        //入力ﾁｪｯｸ
        if (!afOuenCheck()) {
            return false;
        }

        //ｸﾘｱされた場合、最新の明細行を取得
        if ($("#hidClearOnOff").val() == "1") {
            xRowIndex = xRowIndexOuen
        }

        for (xIdx = 0; xIdx < xRowIndex; xIdx++) {
            xTenpoArray.push($("#selTenpo_" + xIdx).val());
            xBushoArray.push($("#selBusho_" + xIdx).val());
            xStartArray.push($("#txtStart_" + xIdx).val());
            xEndArray.push($("#txtEnd_" + xIdx).val());
            xShiharaiArray.push($("#hidrdoShiharai_" + xIdx).val());
            $("#txtMoney_" + xIdx).val($("#txtMoney_" + xIdx).val().replace(/,/g, ""));
            xMoneyArray.push($("#txtMoney_" + xIdx).val());
        }
        // 自店交通費
        if ($("#hidJitenKotuhiFlg").val() == 1) {
            $("#txtJitenKotuhi").val($("#txtJitenKotuhi").val().replace(/,/g, ""));
            xJitenKotuhiArray.push($("#txtJitenKotuhi").val());
            xJitenKotuhiBeforeArray.push($("#hidJitenKotuhi").val());
        } else {
            xJitenKotuhiArray.push(0);
            xJitenKotuhiBeforeArray.push(0);
        }

        var xDataMap = {
              ShoriMode: 1
            , SessionId: $("#OuenSessionId").val()
            , CreateDate: $("#OuenCreateDate").val()
            , KigyoCd: $("#hidKigyoCd").val()
            , SyainCd: $("#hidOuenSyainCd").val()
            , YMD: $("#hidYMD").val()
            , RowIndex: xRowIndex
            , RowIndexOuen: xRowIndexOuen
            , JitenKotuhiFlg: $("#hidJitenKotuhiFlg").val()
            , JitenKotuhiMst: $("#hidJitenKotuhiMst").val()
            , JitenKotuhiClr: $("#hidJitenKotuhiClr").val()
            , SyainTenpoCd: $("#hidOuenShainTenpoCd").val()
            , TenpoCd: xTenpoArray.join("\t")
            , BushoCd: xBushoArray.join("\t")
            , Start: xStartArray.join("\t")
            , End: xEndArray.join("\t")
            , Money: xMoneyArray.join("\t")
            , Shiharai: xShiharaiArray.join("\t")
            , JitenKotuhi: xJitenKotuhiArray.join("\t")
            , JitenKotuhiBefore: xJitenKotuhiBeforeArray.join("\t")
            , KotuhiKasanKubun: $("#hidKotuhiKasanKubun").val()
			, OnlyKigyoBusho: $("#idOnlyKigyoBusho").val()
        }

        csAspitLoad({
            selector   : "#divOuenNyuryoku"
            ,name       : "asOuenUpdate"
            ,url        : "../tbf050/ouen.asp"
            ,data       : xDataMap
            ,procid     : xProcID
            , success: function (responseText, textStatus, jqXHR) { // 正常系処理
                //明細画面にｲﾒｰｼﾞを反映させる	
                if ($(responseText).find("#hidOuenCnt").val() != 0) {
                    $("#imgOuen_" + xMeisaiIndex).html("有");
                } else {
                    $("#imgOuen_" + xMeisaiIndex).html("<img src='<%=G_CON_IMG_BTN_ARROW_DOUBLE%>'/>");
                }
            }
            , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                alert("非同期通信に失敗しました");
            }
        });
    }

    //-->
</script>

<%
End Sub
%>