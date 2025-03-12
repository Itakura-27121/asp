<!-- download_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : download_js.asp
'*  機能概要　　　: ﾀﾞｳﾝﾛｰﾄﾞ用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.7 新規作成 by 高木
'*                : Rev 19.11.28 No.26 会計連携ダウンロードタイムアウトエラーの改善（s-1011） by 松尾
'*                : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*                : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'*                : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田  
'************************************************************************
%>

<%
Sub asCreateDLJyokenJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateDLJyokenJavascript() 
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞ条件入力用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev 11.11.7 新規作成 by 高木
'*            : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*            : Rev 19.11.28 No.26 会計連携ダウンロードタイムアウトエラーの改善（s-1011） by 松尾
'*            : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'*            : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田  
'************************************************************************
    
    'エラー発生時はJavascriptを読み込まない
    If apstrMessage <> "" Then Exit Sub
%>
<script type="text/javascript">
<!--
    <%
        'SQL文チェック(禁則文字チェック)
    Call csFuncChkSQL
    '中括弧有無チェック
    Call csFuncChkBracket()
%>

    $(function(){
        
        // 『検索条件』ラジオ変更時処理
        $("*[name=rdoSearchJyoken]").click(function(){afOnClickSearchJyoken(this)})
        
        // 『対象期間』ラジオ変更時処理
        $("*[name=rdoTargetKikan]").click(function(){
            if ($(this).val() == 1) {
                //--- 単日・月指定
                $("#idTargetKikanArea_End select, #idTargetKikanArea_End input").attr("disabled", true);
                $("#idFromTo").hide();
                $("#idCalender3").hide();
                $("#idCalender4").show();
            } else {
                //--- 範囲指定
                $("#idTargetKikanArea_End select, #idTargetKikanArea_End input").removeAttr("disabled");
                $("#idFromTo").show();
                $("#idCalender3").show();
                $("#idCalender4").hide();
            }
        })
        
        // 『対象期間』セレクト変更時処理
        $("#idTargetKikanArea_Start select, #idTargetKikanArea_Start input").change(function(){
            afGetYoubi_Start();
        })
        $("#idTargetKikanArea_End select, #idTargetKikanArea_End input").change(function(){
            afGetYoubi_End();
        })
            
        // DLﾊﾟﾀｰﾝ変更時処理
        $("*[name=selDLPattern]").change(function(){
            afOnChangeDLPattern($(this).val());
        })
        // DLﾊﾟﾀｰﾝ名(ﾗﾍﾞﾙ)初期表示処理
        if ($("*[name=selDLPattern]").css("display") == "none") {
            return;
        }else{
            afOnChangeDLPattern($("*[name=selDLPattern]").val());
        }
        
        // 初期表示処理
        afOnLoad();
        
    });

    //『検索条件』ラジオ変更時処理関数
    function afOnClickSearchJyoken(vObj) {
        if ($(vObj).val() == 1) {
            //--- 月度
            $("#idTargetKikanArea_Start_Day").hide();
            $("#idTargetKikanArea_End_Day").hide();
            $("#idSpanSearchJyoken").html("単月");

            //--- 月度指定時は単月とする
            $("input[name=rdoTargetKikan]").val([1]);
            $("#rdoTargetKikan_2").attr("disabled", true);
            $("#idTargetKikanArea_End select, #idTargetKikanArea_End input").attr("disabled", true);
            
            //--- 決算日の前月をセット（From・To）
            if (frmJyoken.hidReturnFlg.value == 0){
                $("#idStartY").val([frmJyoken.hidYear.value]);
                $("#idStartM").val([frmJyoken.hidGatsudoMonth.value]);
                $("#idEndY").val([frmJyoken.hidYear.value]);
                $("#idEndM").val([frmJyoken.hidGatsudoMonth.value]);
            }
            
        } else {
            //--- 日付
            $("#idTargetKikanArea_Start_Day").show();
            $("#idTargetKikanArea_End_Day").show();
            $("#idSpanSearchJyoken").html("単日");
            $("#rdoTargetKikan_2").attr("disabled", false);
            $("#idCalender3").hide();
            $("#idCalender4").show();

            //--- 初期値の表示
            if (frmJyoken.hidReturnFlg.value == 0){
                $("#idStartY").val([frmJyoken.hidYear.value]);
                $("#idStartM").val([frmJyoken.hidMonth.value]);
                $("#idStartD").val([frmJyoken.hidDay.value]);
                $("#idEndY").val([frmJyoken.hidYear.value]);
                $("#idEndM").val([frmJyoken.hidMonth.value]);
                $("#idEndD").val([frmJyoken.hidDay.value]);
            }
        }
    }
    

    // DLﾊﾟﾀｰﾝ変更時処理
    function afOnChangeDLPattern(xDLPatternCd) {
        var xName   = $("*[name=hidDlFileName_" + xDLPatternCd + "]").val();
        var jKbn    = $("*[name=hidDLpatternKbn_" + xDLPatternCd + "]").val();
        var jTaisyoKikanKbn = $("*[name=hidTaisyoKikanKbn_" + xDLPatternCd + "]").val();
        var xObj    = $("*[name=rdoSearchJyoken]").get();

        //対象期間制御をかける
        if(jTaisyoKikanKbn == 1){
            //月度のみ使用可
            $("#rdoSearchJyoken_1").removeAttr("disabled");
            $(xObj).val([1]);
            $("#rdoSearchJyoken_2").attr('disabled', true);
        }else if(jTaisyoKikanKbn == 2){
            //日付のみ使用可
            $("#rdoSearchJyoken_2").removeAttr("disabled");
            $(xObj).val([2]);
            $("#rdoSearchJyoken_1").attr('disabled', true);
        }else {
            $("#rdoSearchJyoken_1").removeAttr("disabled");
            $("#rdoSearchJyoken_2").removeAttr("disabled");
        }

        $("*[name=rdoSearchJyoken]:checked").trigger("click");
        asSetDLPatternAjax(xDLPatternCd);
    }

    //DLパターン変更時Ajax処理
    var apResultDLPatternInfo
    function asSetDLPatternAjax(xDLPatternCd) {

        var xDataMap = {};
        xDataMap["intPatternCd"] = xDLPatternCd.substr(xDLPatternCd.length - 4, 4);
        xDataMap["lngKigyoCd"] = xDLPatternCd.substr(0,8);
        xDataMap["strKitenDay"] = $("#hidKitenDay").val();
        xDataMap["intReturnFlg"] = $("#hidReturnFlg").val();
        // Ajax処理実施
        $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});


        $.ajax({
            url: "../tsf230/pattern_redisplay_Ajax.asp",
            data: xDataMap,
            success: function(text, textStatus) {

                try {
                    <%'検索条件表示初期化処理・レイヤを表示 '%>
                    apResultDLPatternInfo = $.parseJSON(text);
                    if (apResultDLPatternInfo.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                        asInitialize_KensakuJoken(false);
                } else {
                        afShowMessage("<% Response.Write MSG_ERR001 %>");
            }
        } catch (e) {
        //afShowMessage("<% Response.Write MSG_ERR001 %>");
                    <%If apblnDegugMode Then%>
                    <%'エラー内容を明細部に表示 '%>
                    $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        }
    },
    error: function(xhr, textStatus, errorThrown) {
        <%' ajaxエラー '%>
        //afShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnDegugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(xhr.responseText);
        $("#divMeisai").show();
        <%End If%>

        },
    complete: function(xhr, textStatus) {
        csSessionCheck_Ajax(xhr.responseText);
        <%'ajaxWait画面非表示化'%>
        afAjaxWaitHide();
    }
    });

    }

    //検索条件初期化
    function asInitialize_KensakuJoken() {
    
        $("#idDlInitFileName").html("(" + apResultDLPatternInfo.strDLFileName + ")");
        if (apResultDLPatternInfo.intReturnFlg == "0") {
            $("*[name=txtDlFileName]").val(apResultDLPatternInfo.strDLFileName);
            //圧縮形式
            $("input[name=rdoArchiveType]").val([apResultDLPatternInfo.intAsshukuKbn]);
            //経費区分
            $("input[name=rdoKeihiKbn]").val([apResultDLPatternInfo.intKeihiKbn]);
            if (apResultDLPatternInfo.intKeihiKbnFlg == 1) {
                $("#idAreaKeihiKbn").show();
            } else {
                $("#idAreaKeihiKbn").hide();
            }
            //経費区分表示フラグ
            $("#hidKeihiKbnFlg").val(apResultDLPatternInfo.intKeihiKbnFlg);
            //仕入先セレクト表示フラグ
            $("#hidShiiresakiFlg").val(apResultDLPatternInfo.intShiiresakiFlg);
            //FC企業セレクト表示フラグ
            $("#hidFcOwnerFlg").val(apResultDLPatternInfo.intFcOwnerFlg);
            //店舗セレクト表示フラグ
            $("#hidTenpoFlg").val(apResultDLPatternInfo.intTenpoFlg);
            //請求書システム承認データ抽出表示フラグ
             //請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ= 1 のダウンロードパターン
            $("#hidSeikyusyoTyusyutsuFlg").val(apResultDLPatternInfo.intSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg);
             //請求書発行システムのモジュールを利用するユーザが存在する企業のユーザ
            $("#hidModuleUserKigyoFlg").val(apResultDLPatternInfo.intModuleUserKigyo_Setting);

            if (apResultDLPatternInfo.intShiiresakiFlg == "1") { 
                $("#idAreaShiiresakiSelect").show();
                //仕入先セレクト
                if ($("#idShiiresakiSelector").val() == null) { 
                    setTimeout(asInitialize_KensakuJoken,500);
                }       
                $("*","#idShiiresakiSelector").prop("selected",false);
                var xShiireIdxTbl = apResultDLPatternInfo.strShiiresakiCdList.split(",");
                for (var xIdx = 0; xIdx < xShiireIdxTbl.length; xIdx++) {
                    $("#idShiiresakiSelectoeOption_" + Number(xShiireIdxTbl[xIdx])).prop("selected",true);
                }
            } else {
                $("#idAreaShiiresakiSelect").hide();
            }

            if (apResultDLPatternInfo.intFcOwnerFlg == "1") { 
                //FC企業セレクト
                $("#idAreaFCSelect").show();
                <% If Right(Session("PROCID"), 1) = "1" Then %>
                    $("*","#idKigyoSelector").prop("selected",false);
                var xFcOwnerTbl = apResultDLPatternInfo.strFcOwnerCdList.split(",");
                for (var xIdx = 0; xIdx < xFcOwnerTbl.length; xIdx++) {
                    $("#idKigyoSelectorOption_" + Number(xFcOwnerTbl[xIdx])).prop("selected",true);
                }
                <% Else %>
                    $("#idFCOwnerSelector").val(apResultDLPatternInfo.strFcOwnerCdList);
                <% End If %>
                } else {
                $("#idAreaFCSelect").hide();
            }

            //対象選択区分(仕入先・FC企業・店舗)
            if (apResultDLPatternInfo.intSelectKbn_Shiiresaki == "1") {
                $("#chkSelectShiiresaki_Reverse").prop("checked", true);
            } else {
                $("#chkSelectShiiresaki_Reverse").prop("checked", false);
            }
            if (apResultDLPatternInfo.intSelectKbn_FcOwner == "1") {
                $("#chkSelectFCOwner_Reverse").prop("checked", true);
            } else {
                $("#chkSelectFCOwner_Reverse").prop("checked", false);
            }
            if (apResultDLPatternInfo.intSelectKbn_Tenpo == "1") {
                $("#chkSelectTenpo_Reverse").prop("checked", true);
            } else {
                $("#chkSelectTenpo_Reverse").prop("checked", false);
            }
            //事業者区分
            if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "0") {
                $("#chkZigyosyaKbnMisettei").prop("checked", true);
                $("#chkZigyosyaKbnKazei").prop("checked", false);
                $("#chkZigyosyaKbnMenzei").prop("checked", false);
            } else if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "1") {
                $("#chkZigyosyaKbnMisettei").prop("checked", false);
                $("#chkZigyosyaKbnKazei").prop("checked", true);
                $("#chkZigyosyaKbnMenzei").prop("checked", false);
            } else if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "2") {
                $("#chkZigyosyaKbnMisettei").prop("checked", false);
                $("#chkZigyosyaKbnKazei").prop("checked", false);
                $("#chkZigyosyaKbnMenzei").prop("checked", true);
            } else if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "0,1") {
                $("#chkZigyosyaKbnMisettei").prop("checked", true);
                $("#chkZigyosyaKbnKazei").prop("checked", true);
                $("#chkZigyosyaKbnMenzei").prop("checked", false);
            } else if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "0,2") {
                $("#chkZigyosyaKbnMisettei").prop("checked", true);
                $("#chkZigyosyaKbnKazei").prop("checked", false);
                $("#chkZigyosyaKbnMenzei").prop("checked", true);
            } else if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "1,2") {
                $("#chkZigyosyaKbnMisettei").prop("checked", false);
                $("#chkZigyosyaKbnKazei").prop("checked", true);
                $("#chkZigyosyaKbnMenzei").prop("checked", true);
            } else if (apResultDLPatternInfo.intCheck_ZigyosyaKbn == "0,1,2") {
                $("#chkZigyosyaKbnMisettei").prop("checked", true);
                $("#chkZigyosyaKbnKazei").prop("checked", true);
                $("#chkZigyosyaKbnMenzei").prop("checked", true);
            } else {
                $("#chkZigyosyaKbnMisettei").prop("checked", false);
                $("#chkZigyosyaKbnKazei").prop("checked", false);
                $("#chkZigyosyaKbnMenzei").prop("checked", false);
            }
            //事業者登録番号（登録有り）
            if (apResultDLPatternInfo.intCheck_ZigyosyaNbAri == "1") {
                $("#chkZigyosyaTorokuNbAri").prop("checked", true);
            } else {
                $("#chkZigyosyaTorokuNbAri").prop("checked", false);
            }
            //事業者登録番号（登録無し）
            if (apResultDLPatternInfo.intCheck_ZigyosyaNbNashi == "1") {
                $("#chkZigyosyaTorokuNbNashi").prop("checked", true);
            } else {
                $("#chkZigyosyaTorokuNbNashi").prop("checked", false);
            }
            //請求書システム承認データ抽出
            if (apResultDLPatternInfo.intCheck_SeikyuTyusyutsu == "1") {
                $("#chkSeikyusyoTyusyutsu").prop("checked", true);
            } else {
                $("#chkSeikyusyoTyusyutsu").prop("checked", false);
            }
            //店舗セレクト
            if (apResultDLPatternInfo.intTenpoFlg == "1") { 
                $("#idAreaTenpoSelect").show();
                $("*","#idTenpoSelector").prop("selected",false);
                var xTenpoIdxTbl = apResultDLPatternInfo.strTenpoCdList.split(",");
                for (var xIdx = 0; xIdx < xTenpoIdxTbl.length; xIdx++) {
                    $("#idTenpoSelectoeOption_" + xTenpoIdxTbl[xIdx]).prop("selected",true);
                }
            } else {
                $("#idAreaTenpoSelect").hide();
            }
            //事業者区分の表示制御
            if (apResultDLPatternInfo.intShiiresakiFlg == 1) {
                $("#idAreaZigyosyaKbn").show();
            } else {
                $("#idAreaZigyosyaKbn").hide();
            }
            //事業者登録番号の表示制御
            if (apResultDLPatternInfo.intShiiresakiFlg == 1) {
                $("#idAreaZigyosyaTorokuNb").show();
            } else {
                $("#idAreaZigyosyaTorokuNb").hide();
            }
            //請求書システム承認済データ抽出の表示制御
            if (apResultDLPatternInfo.intSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg == 1 && frmJyoken.hidModuleUserKigyoSetting.value >= 1 && frmJyoken.hidSyoninRouteSetting.value >= 1) {
                $("#idAreaSeikyusyoTyusyutsu").show();
            } else {
                $("#idAreaSeikyusyoTyusyutsu").hide();
            }
        } else {
            if (apResultDLPatternInfo.intKeihiKbnFlg == 1) {
                $("#idAreaKeihiKbn").show();
            } else {
                $("#idAreaKeihiKbn").hide();
            }
            if (apResultDLPatternInfo.intShiiresakiFlg == "1") { 
                $("#idAreaShiiresakiSelect").show();
            } else {
                $("#idAreaShiiresakiSelect").hide();
            }
            if (apResultDLPatternInfo.intFcOwnerFlg == "1") { 
                //FC企業セレクト
                $("#idAreaFCSelect").show();
            } else {
                $("#idAreaFCSelect").hide();
            }
            if (apResultDLPatternInfo.intTenpoFlg == "1") { 
                //店舗セレクト
                $("#idAreaTenpoSelect").show();
            } else {
                $("#idAreaTenpoSelect").hide();
            }
            //事業者区分の表示制御
            if (apResultDLPatternInfo.intShiiresakiFlg == 1) {
                $("#idAreaZigyosyaKbn").show();
            } else {
                $("#idAreaZigyosyaKbn").hide();
            }
            //事業者登録番号の表示制御
            if (apResultDLPatternInfo.intShiiresakiFlg == 1) {
                $("#idAreaZigyosyaTorokuNb").show();
            } else {
                $("#idAreaZigyosyaTorokuNb").hide();
            }
            //請求書システム承認済データ抽出の表示制御
            if (apResultDLPatternInfo.intSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg == 1 && frmJyoken.hidModuleUserKigyoSetting.value >= 1 && frmJyoken.hidSyoninRouteSetting.value >= 1) {
                $("#idAreaSeikyusyoTyusyutsu").show();
            } else {
                $("#idAreaSeikyusyoTyusyutsu").hide();
            }
        }

    }


    // 初期表示時処理
    function afOnLoad() {
        $("*[name=rdoSearchJyoken]:checked").trigger("click");
        $("*[name=rdoTargetKikan]:checked").trigger("click");
        afGetYoubi_Start();
        afGetYoubi_End();
        frmJyoken.hidReturnFlg.value = 0;
    }

    // リセットボタン押下時処理
    function afOnClickResetButton() {
        if (!confirm(MSG_COMF016)) {
            return false;
        }
        frmJyoken.hidReturnFlg.value = 0;
    
        //--- 初期値セット
        $("input[name=rdoSearchJyoken]").val([2]);
        $("input[name=rdoTargetKikan]").val([2]);

        $("#idShiiresakiSelector").val([0]);
        if (frmJyoken.hidFcMode.value == 0){
            $("#idFCOwnerSelector").val([0]);
        }else{
            $("#idKigyoSelector").val([0]);
        }

        $("#idDLPattern").val([frmJyoken.hidSelDLPatternTop.value]);
        $("*[name=txtDlFileName]").val(['']);

        $("*[name=rdoSearchJyoken]:checked").trigger("click");
        $("*[name=rdoTargetKikan]:checked").trigger("click");
        afOnChangeDLPattern($("*[name=selDLPattern]").val());
        afGetYoubi_Start();
        afGetYoubi_End();
    }

    // 開始日の曜日取得
    function afGetYoubi_Start() {
        <% csGetDayname "document.frmJyoken.selStartY", _
        "document.frmJyoken.selStartM", _
        "document.frmJyoken.selStartD","idStartYoubi" %>
        }
    function afGetYoubi_End() {
        <% csGetDayname "document.frmJyoken.selEndY", _
        "document.frmJyoken.selEndM", _
        "document.frmJyoken.selEndD","idEndYoubi" %>
        }

    // ダウンロード押下時処理
    function afOnClickDownload() {
    
        // クッキー保存
        csSetCookie("rdoSearchJyoken", $("*[name=rdoSearchJyoken]:checked").val());
    
        // 『対象日付』チェック
        // 開始年のテキスト入力に対応
        <% csToHankaku  "frmJyoken.selStartY" %>    // (From)全角⇒半角
        <% csIsCode     "frmJyoken.selStartY" %>    // (From)数値チェック
        if ($("*[name=selStartY]").val().length != 4 ) {
            alert("日付の設定が誤っています");
            $("*[name=selStartY]").focus();
            return false
        }
        if ($("*[name=selStartY]").val() < 1900 || $("*[name=selStartY]").val() > 2999 ) {
            alert("日付の設定が誤っています");
            $("*[name=selStartY]").focus();
            return false
        }
        if ($("*[name=rdoTargetKikan]:checked").val() == "1") {
            if ($("*[name=rdoSearchJyoken]:checked").val() == "1") {
                // 単月指定の場合
            } else {
                // 単日指定の場合
                <% csChkDate     "frmJyoken.selStartY","frmJyoken.selStartM","frmJyoken.selStartD" %>
                }
        } else {
            // 範囲指定の場合
            // 終了年のテキスト入力に対応
            <% csToHankaku  "frmJyoken.selEndY" %>  // (From)全角⇒半角
            <% csIsCode     "frmJyoken.selEndY" %>  // (From)数値チェック
            if ($("*[name=selEndY]").val().length != 4) {
                alert("日付の設定が誤っています");
                $("*[name=selEndY]").focus();
                return false
            }
            if ($("*[name=selEndY]").val() < 1900 || $("*[name=selEndY]").val() > 2999 ) {
                alert("日付の設定が誤っています");
                $("*[name=selEndY]").focus();
                return false
            }
            if ($("*[name=rdoSearchJyoken]:checked").val() == "1") {
                // 月範囲指定の場合
                if ($("*[name=selStartY]").val() > $("*[name=selEndY]").val()) {
                    alert("日付の範囲指定が誤っています");
                    $("*[name=selStartY]").focus();
                    return false
                } else if ($("*[name=selStartY]").val() == $("*[name=selEndY]").val()) {
                    if ($("*[name=selStartM]").val() > $("*[name=selEndM]").val()) {
                        alert("日付の範囲指定が誤っています");
                        $("*[name=selStartM]").focus();
                        return false;
                    }
                }
            } else {
                // 日範囲指定の場合
                <% csChkDate     "frmJyoken.selStartY","frmJyoken.selStartM","frmJyoken.selStartD" %>
                <% csChkDate     "frmJyoken.selEndY"  ,"frmJyoken.selEndM"  ,"frmJyoken.selEndD" %>
                <% csDatecompare "frmJyoken.selStartY","frmJyoken.selStartM","frmJyoken.selStartD", _
                "frmJyoken.selEndY"  ,"frmJyoken.selEndM"  ,"frmJyoken.selEndD" %>
                }
            // 範囲チェック(期間の指定範囲がxか月を超えている場合はエラー)
            var xStartDate = new Date($("#idStartY").val() + '/' + $("#idStartM").val() + '/' + $("#idStartD").val());
            var xEndDate = new Date($("#idEndY").val() + '/' + $("#idEndM").val() + '/' + $("#idEndD").val());
        
            xStartDate.setMonth(xStartDate.getMonth() + 1);
            xStartDate.setDate(xStartDate.getDate() - 1);
        
            // チェックエラーの場合、メッセージを表示しフォーカスを当てる
            if (xStartDate < xEndDate){
                $("#idStartY").focus();
                alert("日付の範囲指定は1カ月以内を設定してください。");
                return false;
            }
        }
        // 『DLファイル名』チェック(ファイル名に使用不可の文字は消す)
        if (!csFuncChkSQL(frmJyoken.txtDlFileName)) {
            return false;
        }
        if (!csFuncChkBracket(frmJyoken.txtDlFileName)) {
            return false;
        }
        if (!cfValidateFileName(frmJyoken.txtDlFileName)) {
            return false;
        }
        <% csChkLength  "document.frmJyoken.txtDlFileName","50" %>

        //『圧縮形式チェック』
        if ($("input[name=rdoArchiveType]:checked").val() == null) {
            alert("圧縮形式を選択してください。");
            return false;
        }
        //『経費区分チェック』
        if (apResultDLPatternInfo.intKeihiKbnFlg == "1" && $("input[name=rdoKeihiKbn]:checked").val() == null) {
            alert("経費区分を選択してください。");
            return false;
        }

        // 『仕入先チェック』
        if (apResultDLPatternInfo.intShiiresakiFlg == "1" && $("#idShiiresakiSelector").val() == null ) {
            alert("仕入先を選択してください。");
            return false;
        }

        // 『ダウンロード不可リスト取得』
        <% 
            Dim xStrShiiresaki
            Dim xStrShiiresakiList()
            Dim i
            Dim xintNotDL_ShiiresakiListCnt

            xintNotDL_ShiiresakiListCnt = apintNotDL_ShiiresakiListCnt

            ReDim xStrShiiresakiList(apintNotDL_ShiiresakiListCnt - 1)
            If IsArray(aparrNotDL_ShiiresakiList) And apintNotDL_ShiiresakiListCnt - 1 >= 0 Then
                For i = 0 To UBound(aparrNotDL_ShiiresakiList,2)
                   xStrShiiresakiList(i) = aparrNotDL_ShiiresakiList(0,i)
                Next
                End if
                If apintNotDL_ShiiresakiListCnt = 1 Then
                xStrShiiresaki = xStrShiiresakiList(0)
                End If
                If apintNotDL_ShiiresakiListCnt >= 2 Then
                    xStrShiiresaki = Join(xStrShiiresakiList,""",""")
                End if
         %>

            let aparrNotDL_ShiiresakiList = [ "<%= xStrShiiresaki %>" ]
            //ダウンロードバッチ実行フラグ(値が１のとき、バッチ実行)
            let dlBatchExecFlg = 0
            let displayShiiresakiValue
            
        //画面で選択された仕入先と、DBから取得したダウンロード不可の仕入先リストを比較し、ダウンロード可否を判断する処理
        //画面で選択された仕入先が「全て」ダウンロード不可の仕入先リストに含まれている場合はダウンロードバッチを実行せず画面にポップアップを表示する
            if (apResultDLPatternInfo.intShiiresakiFlg == "1" && $("#idShiiresakiSelector").val() != null ) { 
                //画面上で「全ての仕入先」が選択されている または 「選択仕入先以外を抽出」が選択されている場合
                if ($("#idShiiresakiSelector").val() == "0" || document.getElementById("chkSelectShiiresaki_Reverse").checked) {
                    displayShiiresakiValue = $("#idShiiresakiSelector option:not(:selected)").map(function() {
                        return $(this).val();
                    }).get();
                //画面上で仕入先が一つまたは複数選択されている場合
                } else {
                    displayShiiresakiValue = $("#idShiiresakiSelector").map(function() {
                        return $(this).val();
                    }).get();
                }
                for (i=0; i <  displayShiiresakiValue.length ; i++) {
                    if ( aparrNotDL_ShiiresakiList.includes(displayShiiresakiValue[i]) || displayShiiresakiValue[i]  == "0" ) {
                         } else {
                             //DL可のデータがあるということなのでフラグを1に変更し、繰り返し終了
                            dlBatchExecFlg = 1
                            break;
                         }
                     }                    
                      //フラグが０の場合は全てDL不可リストに含まれるということなので、ポップアップを表示
                if (dlBatchExecFlg == 0) {
                    alert("この仕入先のデータはダウンロードできません。");
                    return false;  
                }
            }

        <% If apSelFCFlg = 0 Then %>
            <% If Right(Session("PROCID"), 1) = "1" Then %>
        // 『FC企業チェック』
            if (apResultDLPatternInfo.intFcOwnerFlg == "1" && $("#idKigyoSelector").val() == null ) {
                alert("FC企業を選択してください。");
                return false;
            }   
        <% Else %>
        if (apResultDLPatternInfo.intFcOwnerFlg == "1" && $("#idFCOwnerSelector").val() == null ) {
            alert("FC企業を選択してください。");
            return false;
        }   
        <% End If%>
    <% End If%>
        // 『店舗チェック』
    if ( $("#idTenpoSelector").val() == null ) {
        alert("店舗を選択してください。");
        return false;
    }
        //『事業者区分チェック』
    if (apResultDLPatternInfo.intShiiresakiFlg == 1 && $("input[name=chkZigyosyaKbnMisettei]:checked").val() == null && $("input[name=chkZigyosyaKbnKazei]:checked").val() == null && $("input[name=chkZigyosyaKbnMenzei]:checked").val() == null){
        alert("事業者区分のチェックは1つ以上選択してください。");
        return false;
    }
        //『事業者登録番号チェック』
    if (apResultDLPatternInfo.intShiiresakiFlg == 1 && $("input[name=chkZigyosyaTorokuNbAri]:checked").val() == null && $("input[name=chkZigyosyaTorokuNbNashi]:checked").val() == null) {
        alert("事業者登録番号のチェックは1つ以上選択してください。");
        return false;
    }
        // チェックOK
        return true;    
    }

    // -->
</script>
<%
End Sub
%>

<%
Sub asCreateDownloadJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateDownloadJavascript() 
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞ処理用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev 11.11.7 新規作成 by 高木
'************************************************************************
    
    'エラー発生時はJavascriptを読み込まない
    If apstrMessage <> "" Then Exit Sub
%>
<script type="text/javascript">
<!--

    var agIntervalExec;
    var agAjaxFlag = false;

    // ダウンロード処理進行のチェック
    function cfCheckDownloadProcess() {
        // Ajax処理中の場合処理を行わない
        if (agAjaxFlag == true) {
            return;
        }
        agAjaxFlag = true;
        // Ajax処理実施
        $.ajaxSetup({timeout:10000, type:"GET"});

        $("#idStatusMessage").load
            (  "../tsf230/download_Ajax.asp"
                , {  hidSessionId   : <%= agstrDownload_SessionId%>
                , hidCreateDate     : EscapeSJIS('<%= agstrDownload_CreateDate%>')
                , hidServerName     : EscapeSJIS('<%= agstrDownload_ServerName%>')

                , hidSearchJyoken   : frmDownLoad.hidSearchJyoken.value
                , hidTargetKikan    : frmDownLoad.hidTargetKikan.value
                , hidselStartY      : frmDownLoad.hidselStartY.value
                , hidselStartM      : frmDownLoad.hidselStartM.value
                , hidselStartD      : frmDownLoad.hidselStartD.value
                , hidselEndY        : frmDownLoad.hidselEndY.value
                , hidselEndM        : frmDownLoad.hidselEndM.value
                , hidselEndD        : frmDownLoad.hidselEndD.value
                , hidselDLPattern   : frmDownLoad.hidselDLPattern.value
                , hidtxtDlFileName  : EscapeSJIS(frmDownLoad.hidtxtDlFileName.value)
                , hidselShiireList  : EscapeSJIS(frmDownLoad.hidselShiireList.value)
                , hidselFCList      : EscapeSJIS(frmDownLoad.hidselFCList.value)
            
                }
             , function(text, status) {cfCheckDownloadProcess_CallBack(text, status);}
            );
    }
    // ダウンロード処理進行のチェック(コールバック)
    function cfCheckDownloadProcess_CallBack(text, status) {

        if (status == "success") {
            if (text.indexOf("お待ち下さい") == -1) {
                // 処理終了
                agIntervalExec = null;
                $("#idReturn").show();
                $("#idSaveJoken").show();
            } else {
                // 処理中
                agAjaxFlag = false;
            }
        }
    }
    // 戻るボタン押下
    function asjBackToSelect() {
        frmDownLoad.hidReturnFlg.value = 1;
        frmDownLoad.submit();
    }

    //上書保存ボタン押下
    function asjSaveJoken() {
        if (!confirm("ダウンロードパターン設定の検索条件を上書きします。\n宜しいですか。")) {
            return;
        }
    
        var xDataMap = {
            strSessionProcID    : "<% = SESSION("PROCID") %>"
            ,strCreateDate      : $("#hidWorkDateTime").val()
            ,intPatternCd       : $("#hidPatternCd").val()
    };

    $("#spanStatusMessage").load
    (   "../tsf230/download_save_Ajax.asp"
        , xDataMap
        , function(text, status) {asjSaveJoken_CallBack(text, status);}
    );
    }

    function asjSaveJoken_CallBack(text, status) {
        var xResultInfo;
        <%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
        if (!csSessionCheck_Ajax(text)) {
            return false;
        }
        xResultInfo = $.parseJSON(text);
        if (status == "success") {
            if (xResultInfo.intResultCode == "<%=G_CON_RESULT_CODE_SUCCESSFUL%>") {
                $("#spanStatusMessage").html("登録が完了しました。");
            }else{
                $("#spanStatusMessage").html("<%=MSG_ERR001%>");
            }
        } else if (status == "timeout") {
            <%'タイムアウト %>
            $("#spanStatusMessage").html("<%=MSG_ERR001%>");
        } else {
            <%'通信失敗 %>
            $("#spanStatusMessage").html("非同期通信に失敗しました");
        }
        $("#idSaveJoken").hide();
    }

    function cfDownloadFile() {
        frmFileDownload.submit();
    }

    // -->
</script>
<%
End Sub
%>