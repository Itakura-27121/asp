<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 検索画面用JavaScript
'*  備考        : 
'*  更新履歴    : Rev 11.7.11  新規作成 by 神田
'*              : Rev 15.10.30 マイナス入力許可対応  by 土井
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'*              : Rev 19.8.27 NEC連携での金券反映に関して（s-964）　の対応追記 by 白水
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************

%>

<%
Sub asMeisaiJavaScript()
'************************************************************************
'*  関数名      : Sub asMeisaiJavaScript()
'*  機能概要    : 明細画面のJavaScript作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.7.11  新規作成 by 神田
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'*              : Rev 19.8.27 NEC連携での金券反映に関して（s-964）　の対応追記 by 白水
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<script Language="JavaScript">
<!--

    <%

    Call csFuncToHankaku()
    Call csFuncIsNumeric2()

    %>
    <%
    '******
    '*----- モジュールグローバル変数の宣言
    '******
    %>
    var apInputNumber;
    var apintHasuu = <%=apintHasuu%>;
    <%
    '******
    '*----- 画面ロード時の初期処理
    '******
    %>
    $(function () {

        if (document.frmMeisai){
            if (document.frmMeisai.txtSouuri){
                //入力する場合
                //全てをカンマフォーマットにする
                asAllCanmaFormat();
            }
        }
        if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
            if (!(document.frmMeisai && document.frmMeisai.txtSouuri)) {
                return;
            }
            var xOption;
            var xMaxTop = $("body").innerHeight() - 700;
            var xCreateOption = function(vKey, vLength, vName) {
                var xOption = {"fieldId": "txt" + vKey, "intlength":vLength, "formatComma":true, "name":vName, "validate":afFuncValidate(vKey), "AllowNegative":"false" };
                if (cfEqDeviceType(G_CON_DEVICE_TABLET)) {
                    <%'タブレットの場合、中央に来ないのでTopを指定する'%>
                    var xTop = document.getElementById("lbl" + vKey).getBoundingClientRect().top;
                    xOption["top"] = (xTop < xMaxTop) ? xTop : xMaxTop;
                }
                return xOption
            };
            <%'数値入力用オブジェクト取得'%>
            apInputNumber = new InputNumber();
            apInputNumber.clearInput();
            <%'総売上'%>
            apInputNumber.addInput("lblSouuri", xCreateOption("Souuri", 9, "総売上"));
            <%'割引'%>
            apInputNumber.addInput("lblWaribikiKumi", xCreateOption("WaribikiKumi", 6, "割引(組)"));
            apInputNumber.addInput("lblWaribiki", xCreateOption("Waribiki", 9, "割引"));
            <%'値引'%>
            apInputNumber.addInput("lblNebikiKumi", xCreateOption("NebikiKumi", 6, "値引(組)"));
            apInputNumber.addInput("lblNebiki", xCreateOption("Nebiki", 9, "値引"));
            <%'販促券'%>
            apInputNumber.addInput("lblHansokuKumi", xCreateOption("HansokuKumi", 6, "販促券(枚)"));
            apInputNumber.addInput("lblHansoku", xCreateOption("Hansoku", 9, "販促券"));
            <%'サービス料'%>
            apInputNumber.addInput("lblService", xCreateOption("Service", 9, "サービス料"));
            if($("[name=hidUriageDate]").val() < $("[name=hidReducedTaxRateStartDate]").val()){
                <%'外税対象売上'%>
                apInputNumber.addInput("lblSoto", xCreateOption("Soto", 9, "外税対象売上"));
                <%'内税対象売上'%>
                apInputNumber.addInput("lblUchi", xCreateOption("Uchi", 9, "内税対象売上"));
                <%'消費税'%>
                apInputNumber.addInput("lblSyouhi", xCreateOption("Syouhi", 9, "消費税"));
                <%'内税消費税'%>
                apInputNumber.addInput("lblUchiSyouhi", xCreateOption("UchiSyouhi", 9, "内税消費税"));
            }else{
                <%'外税対象売上'%>
                apInputNumber.addInput("lblSotoStandard", xCreateOption("SotoStandard", 9, "外税対象売上(標準税率分)"));
                apInputNumber.addInput("lblSotoReduce", xCreateOption("SotoReduce", 9, "外税対象売上(軽減税率分)"));
                <%'内税対象売上'%>
                apInputNumber.addInput("lblUchiStandard", xCreateOption("UchiStandard", 9, "内税対象売上(標準税率分)"));
                apInputNumber.addInput("lblUchiReduce", xCreateOption("UchiReduce", 9, "内税対象売上(軽減税率分)"));
                <%'消費税'%>
                apInputNumber.addInput("lblSyouhiStandard", xCreateOption("SyouhiStandard", 9, "消費税(標準税率分)"));
                apInputNumber.addInput("lblSyouhiReduce", xCreateOption("SyouhiReduce", 9, "消費税(軽減税率分)"));
                <%'内税消費税'%>
                apInputNumber.addInput("lblUchiSyouhiStandard", xCreateOption("UchiSyouhiStandard", 9, "内税消費税(標準税率分)"));
                apInputNumber.addInput("lblUchiSyouhiReduce", xCreateOption("UchiSyouhiReduce", 9, "内税消費税(軽減税率分)"));
            }
            <%'非課税対象売上'%>
                apInputNumber.addInput("lblHika", xCreateOption("Hika", 9, "非課税対象売上"));
            <%'値割引税'%>
            apInputNumber.addInput("lblNewaribikiZei", xCreateOption("NewaribikiZei", 9, "値割引税"));
            <%'組数'%>
            apInputNumber.addInput("lblKumi", xCreateOption("Kumi", 6, "組数"));
            <%'客数'%>
            apInputNumber.addInput("lblKyaku", xCreateOption("Kyaku", 6, "客数"));
            <%'現金'%>
            apInputNumber.addInput("lblGenkumi", xCreateOption("Genkumi", 6, "現金(件)"));
            apInputNumber.addInput("lblGen", xCreateOption("Gen", 9, "現金"));
            <%'クレジット'%>
            apInputNumber.addInput("lblCrekumi", xCreateOption("Crekumi", 6, "クレジット(件)"));
            apInputNumber.addInput("lblCre", xCreateOption("Cre", 9, "クレジット"));
            <%'金券'%>
            apInputNumber.addInput("lblKinkumi", xCreateOption("Kinkumi", 6, "金券(件)"));
            apInputNumber.addInput("lblKin", xCreateOption("Kin", 9, "金券"));
            <%'クーポン (釣銭有)'%>
            apInputNumber.addInput("lblCTAkumi", xCreateOption("CTAkumi", 6, "クーポン (釣銭有)(件)"));
            apInputNumber.addInput("lblCTA", xCreateOption("CTA", 9, "クーポン (釣銭有)"));
            <%'クーポン (釣銭無)'%>
            apInputNumber.addInput("lblCTNkumi", xCreateOption("CTNkumi", 6, "クーポン (釣銭無)(件)"));
            apInputNumber.addInput("lblCTN", xCreateOption("CTN", 9, "クーポン (釣銭無)"));
            <%'掛売'%>
            apInputNumber.addInput("lblKakekumi", xCreateOption("Kakekumi", 6, "掛売(件)"));
            apInputNumber.addInput("lblKake", xCreateOption("Kake", 9, "掛売"));
            <%'端数値引'%>
            apInputNumber.addInput("lblHasukumi", xCreateOption("Hasukumi", 6, "端数値引(件)"));
            apInputNumber.addInput("lblHasu", xCreateOption("Hasu", 9, "端数値引"));
            <%'ハンディメニュー取消'%>
            apInputNumber.addInput("lblHandyken", xCreateOption("Handyken", 6, "ハンディメニュー取消(件)"));
            apInputNumber.addInput("lblHandy", xCreateOption("Handy", 9, "ハンディメニュー取消"));
            <%'POSメニュー取消'%>
            apInputNumber.addInput("lblTeiken", xCreateOption("Teiken", 6, "POSメニュー取消(件)"));
            apInputNumber.addInput("lblTei", xCreateOption("Tei", 9, "POSメニュー取消"));
            <%'会計前一括取消'%>
            apInputNumber.addInput("lblBeforeKaikeiken", xCreateOption("BeforeKaikeiken", 6, "会計前一括取消(件)"));
            apInputNumber.addInput("lblBeforeKaikei", xCreateOption("BeforeKaikei", 9, "会計前一括取消"));
            <%'会計後一括取消'%>
            apInputNumber.addInput("lblModoken", xCreateOption("Modoken", 6, "会計後一括取消(件)"));
            apInputNumber.addInput("lblModo", xCreateOption("Modo", 9, "会計後一括取消"));
            <%'準備金'%>
            apInputNumber.addInput("lblJyunbi", xCreateOption("Jyunbi", 9, "準備金"));
            <%'入金'%>
            apInputNumber.addInput("lblNyuken", xCreateOption("Nyuken", 6, "入金(件)"));
            apInputNumber.addInput("lblNyu", xCreateOption("Nyu", 9, "入金"));
            <%'出金'%>
            apInputNumber.addInput("lblSyuken", xCreateOption("Syuken", 6, "出金(件)"));
            apInputNumber.addInput("lblSyu", xCreateOption("Syu", 9, "出金"));
            <%'返金'%>
            apInputNumber.addInput("lblHenken", xCreateOption("Henken", 6, "返金(件)"));
            apInputNumber.addInput("lblHen", xCreateOption("Hen", 9, "返金"));
            <%'レジ残高'%>
            apInputNumber.addInput("lblRejiZan", xCreateOption("RejiZan", 9, "レジ残高"));
            <%'過不足'%>
            apInputNumber.addInput("lblKabu", xCreateOption("Kabu", 9, "過不足"));
		
            <%'仕入準備金'%>
            apInputNumber.addInput("lblShiireJ", xCreateOption("ShiireJ", 9, "仕入準備金"));
            <%'仕入金'%>
            apInputNumber.addInput("lblShiire", xCreateOption("Shiire", 9, "仕入金"));
            <%'繰越準備金'%>
            apInputNumber.addInput("lblKuri", xCreateOption("Kuri", 9, "繰越準備金"));
            <%'釣銭回収額'%>
            apInputNumber.addInput("lblTuri", xCreateOption("Turi", 9, "釣銭回収額"));
            <%'銀行入金額'%>
            apInputNumber.addInput("lblGinnyu", xCreateOption("Ginnyu", 9, "銀行入金額"));
            <%'金種10000'%>
            apInputNumber.addInput("lbl10000", xCreateOption("10000", 4, "金種10000"));
            <%'金種5000'%>
            apInputNumber.addInput("lbl5000", xCreateOption("5000", 4, "金種5000"));
            <%'金種2000'%>
            apInputNumber.addInput("lbl2000", xCreateOption("2000", 4, "金種2000"));
            <%'金種1000'%>
            apInputNumber.addInput("lbl1000", xCreateOption("1000", 4, "金種1000"));
            <%'金種500'%>
            apInputNumber.addInput("lbl500", xCreateOption("500", 4, "金種500"));
            <%'金種100'%>
            apInputNumber.addInput("lbl100", xCreateOption("100", 4, "金種100"));
            <%'金種50'%>
            apInputNumber.addInput("lbl50", xCreateOption("50", 4, "金種50"));
            <%'金種10'%>
            apInputNumber.addInput("lbl10", xCreateOption("10", 4, "金種10"));
            <%'金種5'%>
            apInputNumber.addInput("lbl5", xCreateOption("5", 4, "金種5"));
            <%'金種1'%>
            apInputNumber.addInput("lbl1", xCreateOption("1", 5, "金種1"));
            <%'チケット'%>
            for (var xIdx = 0; xIdx <= frmMeisai.hidTicCnt.value-0; xIdx++) {
                apInputNumber.addInput("lblTM" + xIdx, xCreateOption("TM" + xIdx, 6, $("#hidTicNM" + xIdx).val() + "(回)"));
                apInputNumber.addInput("lblTK" + xIdx, xCreateOption("TK" + xIdx, 9, $("#hidTicNM" + xIdx).val()));
            }
            <%'販促対象売上'%>
            apInputNumber.addInput("lblHansokuTaishoUriage", xCreateOption("HansokuTaishoUriage", 9, "販促対象売上"));
            <%'立替金'%>
            apInputNumber.addInput("lblTatekaeKin", xCreateOption("TatekaeKin", 9, "立替金"));
            <%'領収証発行金額'%>
            apInputNumber.addInput("lblRyoshushoHakkouKingaku", xCreateOption("RyoshushoHakkouKingaku", 9, "領収証発行金額"));
        }
    })

    <%
    '******
    '*----- 明細画面のJavascript関数
    '******
    %>

    <%'
    '************************************************************************
    '*  JS関数名    : afFuncValidate
    '*  機能概要    : 数値入力レイヤの閉じる前に呼び出される関数の取得処理
    '*  引数        : vKey : 識別用のキー文字列
    '*  戻り値      : 数値入力レイヤの閉じる前に呼び出される関数
    '*  備考        : 
    '*  更新履歴    : Rev 16.3.25  No.16_006 InputNumber追加対応 新規作成 by 吉村
    '*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
    '************************************************************************
    %>
    function afFuncValidate(vKey) {
        return function() {
            if ($("#lbl" + vKey).text() == "") {$("#lbl" + vKey).text("0");}
            switch (vKey) {
                case "Souuri":
                case "Waribiki":
                case "Nebiki":
                case "Hansoku":
                case "Service":
                case "Hasu":
                    afSetUriage(apintHasuu);
                    break;
                case "Syouhi":
                case "UchiSyouhi":
                case "NewaribikiZei":
                    afSetGoukei();
                    break;
                case "Gen":
                    afGenkin();
                    break;
                case "Jyunbi":
                case "Nyu":
                case "Syu":
                case "Hen":
                    afSetRiron();
                    break;
                case "RejiZan":
                case "Ginnyu":
                    afSetNyukin();
                    break;
                case "Ginnyu":
                    afSetNyukin();
                    break;
                case "10000":
                    afSetKinsyu(document.frmMeisai.txt10000,txt10000KG,10000);
                    break;
                case "5000":
                    afSetKinsyu(document.frmMeisai.txt5000,txt5000KG,5000);
                    break;
                case "2000":
                    afSetKinsyu(document.frmMeisai.txt2000,txt2000KG,2000);
                    break;
                case "1000":
                    afSetKinsyu(document.frmMeisai.txt1000,txt1000KG,1000);
                    break;
                case "500":
                    afSetKinsyu(document.frmMeisai.txt500,txt500KG,500);
                    break;
                case "100":
                    afSetKinsyu(document.frmMeisai.txt100,txt100KG,100);
                    break;
                case "50":
                    afSetKinsyu(document.frmMeisai.txt50,txt50KG,50);
                    break;
                case "10":
                    afSetKinsyu(document.frmMeisai.txt10,txt10KG,10);
                    break;
                case "5":
                    afSetKinsyu(document.frmMeisai.txt5,txt5KG,5);
                    break;
                case "1":
                    afSetKinsyu(document.frmMeisai.txt1,txt1KG,1);
                    break;
                case "SotoStandard":
                case "SotoReduce":
                    afSetReducedTaxRateItemGoukei(document.frmMeisai.txtSotoStandard, document.frmMeisai.txtSotoReduce, lblSotoGoukei, document.frmMeisai.txtSoto);
                    break;
                case "UchiStandard":
                case "UchiReduce":
                    afSetReducedTaxRateItemGoukei(document.frmMeisai.txtUchiStandard, document.frmMeisai.txtUchiReduce, lblUchiGoukei, document.frmMeisai.txtUchi);
                    break;
                case "SyouhiStandard":
                case "SyouhiReduce":
                    afSetReducedTaxRateItemGoukei(document.frmMeisai.txtSyouhiStandard, document.frmMeisai.txtSyouhiReduce, lblSyouhiGoukei, document.frmMeisai.txtSyouhi);
                    afSetGoukei();
                    break;
                case "UchiSyouhiStandard":
                case "UchiSyouhiReduce":
                    afSetReducedTaxRateItemGoukei(document.frmMeisai.txtUchiSyouhiStandard, document.frmMeisai.txtUchiSyouhiReduce, lblUchiSyouhiGoukei, document.frmMeisai.txtUchiSyouhi);
                    break;
                default:
                    if (vKey.substring(0, 2) === "TK") {
                        if (afCanmaFormat(document.getElementById("txt" + vKey))) {
                            afTicketSum();
                        }
                    }
                    break;
            }
            return true;
        }
    }

    //★★★TextBox 値ｾｯﾄ用関数★★★

    var J_CNT2 = 100;
    var J_CNT5 = 100000;
    var J_CNT9 = 1000000000;

    //数値ﾁｪｯｸ & ｶﾝﾏ編集をはずす　※入力ﾁｪｯｸは行わない
    function afDeleteCanma(vObjct){

        //入力が無い場合、0をｾｯﾄ
        if (vObjct.value == ''){vObjct.value = 0;}
        //全角→半角へ
        csFuncToHankaku(vObjct);
        //ｶﾝﾏ編集からｶﾝﾏをはずす
        if (cfChgStrToNum(vObjct.value)==null){return false;}
        vObjct.value = cfChgStrToNum(vObjct.value);

        return true;
    }

    //数値ﾁｪｯｸ & ｶﾝﾏ編集　※入力ﾁｪｯｸは行わない
    function afCanmaFormat(vObjct){

        if (afDeleteCanma(vObjct)==false){return false;}
        if (cfEqDeviceType(G_CON_DEVICE_PC)) {
            vObjct.value = cfChgNumToStr(vObjct.value , 1);
        } else {
            $("#lbl" + vObjct.id.substring(3)).text(cfNumericToCommaString(vObjct.value));
        }
        return true;
    }

    <%'
    '************************************************************************
    '*  JS関数名    : afSetReducedTaxRateItemGoukei
    '*  機能概要    : 軽減税率対応項目合計のｾｯﾄ
    '*  引数        : vStandardObj   : 標準税率分オブジェクト
    '*              : vReduceObj     : 軽減税率分オブジェクト
    '*              : vGoukeiId      : 合計項目のID
    '*              : vhidGoukeiId   : 合計項目のhiddenオブジェクト
    '*  戻り値      : 無し
    '*  備考        : 
    '*  更新履歴    : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
    '*              : Rev 19.8.27 NEC連携での金券反映に関して（s-964）　の対応追記 by 白水
    '************************************************************************
    %>
    function afSetReducedTaxRateItemGoukei(vStandardObj, vReduceObj, vGoukeiId, vhidGoukeiObj){

        //各項目からｶﾝﾏ編集をはずす
        //標準税率分
        if (afDeleteCanma(vStandardObj) == false){return false;}
        //軽減税率分
        if (afDeleteCanma(vReduceObj) == false){return false;}
	    
        //計算用数値をｾｯﾄ
        var jStandard = vStandardObj.value;
        var jReduce   = vReduceObj.value;
        var jGoukei;
	
        //合計値を算出
        jGoukei = parseInt(jStandard*J_CNT9 + jReduce*J_CNT9)/J_CNT9;
	
        //合計値をｾｯﾄ
        vGoukeiId.innerHTML = "";
        vGoukeiId.innerHTML = cfChgNumToStr(jGoukei , 1);
        vhidGoukeiObj.value = cfChgNumToStr(jGoukei , 1);

        //ｶﾝﾏ編集して戻す
        if (afCanmaFormat(vStandardObj) == false){return false;}
        if (afCanmaFormat(vReduceObj) == false){return false;}
	
        return true;
    }

    //純売上・値引後売上のｾｯﾄ
    function afSetUriage(xHasu){	

        //各項目からｶﾝﾏ編集をはずす
        //総売上
        if (afDeleteCanma(document.frmMeisai.txtSouuri) == false){return false;}
        //割引
        if (afDeleteCanma(document.frmMeisai.txtWaribiki) == false){return false;}
        //値引
        if (afDeleteCanma(document.frmMeisai.txtNebiki) == false){return false;}
        //販促券
        if (afDeleteCanma(document.frmMeisai.txtHansoku) == false){return false;}
        //ｻｰﾋﾞｽ料
        if (afDeleteCanma(document.frmMeisai.txtService) == false){return false;}
        //端数値引
        if (afDeleteCanma(document.frmMeisai.txtHasu) == false){return false;}

        //計算用数値をｾｯﾄ
        var jSouuri   = document.frmMeisai.txtSouuri.value;
        var jWaribiki = document.frmMeisai.txtWaribiki.value;
        var jNebiki   = document.frmMeisai.txtNebiki.value;
        var jHansoku  = document.frmMeisai.txtHansoku.value;
        var jService  = document.frmMeisai.txtService.value;
        var jHasu     = document.frmMeisai.txtHasu.value;
        var jJyunuri;
        var jNebikigo;

        //端数値引区分による判断により、純売上・値引後売上を算出
        if (xHasu==0){
            jJyunuri  = parseInt(jSouuri*J_CNT9 - jWaribiki*J_CNT9 - jNebiki*J_CNT9 - jHansoku*J_CNT9 + jService*J_CNT9)/J_CNT9;	//純売上
            jNebikigo = parseInt(jSouuri*J_CNT9 - jWaribiki*J_CNT9 - jNebiki*J_CNT9 - jHansoku*J_CNT9)/J_CNT9;					//値引後売上
        }else{
            jJyunuri  = parseInt(jSouuri*J_CNT9 - jWaribiki*J_CNT9 - jNebiki*J_CNT9 - jHansoku*J_CNT9 + jService*J_CNT9 - jHasu*J_CNT9)/J_CNT9;//純売上(-端数値引)
            jNebikigo = parseInt(jSouuri*J_CNT9 - jWaribiki*J_CNT9 - jNebiki*J_CNT9 - jHansoku*J_CNT9 - jHasu*J_CNT9)/J_CNT9;					//値引後売上(-端数値引)
        }

        //値引後売上をｾｯﾄ
        txtNebikigo.innerHTML = cfChgNumToStr(jNebikigo , 1);
        //純売上をｾｯﾄ
        txtJyunuri.innerHTML = cfChgNumToStr(jJyunuri , 1);
        document.frmMeisai.hidJyun.value = jJyunuri;

        //ｶﾝﾏ編集して戻す
        document.frmMeisai.txtSouuri.value   = cfChgNumToStr(jSouuri , 1);
        document.frmMeisai.txtWaribiki.value = cfChgNumToStr(jWaribiki , 1);
        document.frmMeisai.txtNebiki.value   = cfChgNumToStr(jNebiki , 1);
        document.frmMeisai.txtHansoku.value  = cfChgNumToStr(jHansoku , 1);
        document.frmMeisai.txtService.value  = cfChgNumToStr(jService , 1);
        document.frmMeisai.txtHasu.value     = cfChgNumToStr(jHasu , 1);
	
        //合計をｾｯﾄ
        if (afSetGoukei()==false){return false;}
	
        return true;
    }

    //合計のｾｯﾄ
    function afSetGoukei(){

        //各項目からｶﾝﾏ編集をはずす
        //消費税
        if (afDeleteCanma(document.frmMeisai.txtSyouhi) == false){return false;}
        //内税消費税
        if (afDeleteCanma(document.frmMeisai.txtUchiSyouhi) == false){return false;}
        //値割引税
        if (afDeleteCanma(document.frmMeisai.txtNewaribikiZei) == false){return false;}
	
        var jJyunuri = cfChgStrToNum(txtJyunuri.innerHTML);
        var jSyouhi  = document.frmMeisai.txtSyouhi.value;
        var jNewari  = document.frmMeisai.txtNewaribikiZei.value;
        var jGoukei;
	
        //合計を算出（値割引税は合計に含まない）
        //	jGoukei = parseInt(jJyunuri*J_CNT9 + jSyouhi*J_CNT9 + jNewari*J_CNT9)/J_CNT9;
        jGoukei = parseInt(jJyunuri*J_CNT9 + jSyouhi*J_CNT9)/J_CNT9;
	
        //合計をｾｯﾄ
        txtGoukei.innerHTML = "";
        txtGoukei.innerHTML = cfChgNumToStr(jGoukei , 1);

        //ｶﾝﾏ編集して戻す
        document.frmMeisai.txtSyouhi.value     = cfChgNumToStr(document.frmMeisai.txtSyouhi.value , 1);
        document.frmMeisai.txtUchiSyouhi.value = cfChgNumToStr(document.frmMeisai.txtUchiSyouhi.value , 1);
        document.frmMeisai.txtNewaribikiZei.value = cfChgNumToStr(jNewari , 1);
	
        return true;
    }

    //現金売上をｾｯﾄ
    function afGenkin(){

        //ｶﾝﾏをはずす
        //現金金額
        if (afDeleteCanma(document.frmMeisai.txtGen) == false){return false;}
	
        var jGenkin = frmMeisai.txtGen.value;
        txtGenuri.innerHTML = "";
        txtGenuri.innerHTML = cfChgNumToStr(jGenkin , 1);
	
        afSetRiron();
    }

    //理論残高
    function afSetRiron(){

        //各項目からｶﾝﾏ編集をはずす
        //準備金
        if (afDeleteCanma(document.frmMeisai.txtJyunbi) == false){return false;}
        //現金金額
        if (afDeleteCanma(document.frmMeisai.txtGen) == false){return false;}
        //入金金額
        if (afDeleteCanma(document.frmMeisai.txtNyu) == false){return false;}
        //出金金額
        if (afDeleteCanma(document.frmMeisai.txtSyu) == false){return false;}
        //返金金額
        if (afDeleteCanma(document.frmMeisai.txtHen) == false){return false;}
	
        var jJyunbi = frmMeisai.txtJyunbi.value;
        var jGen    = frmMeisai.txtGen.value;
        var jNyu    = frmMeisai.txtNyu.value;
        var jSyutu  = frmMeisai.txtSyu.value;
        var jhen    = frmMeisai.txtHen.value;
        var jRiron;
	
        //理論残高
        jRiron = parseInt(jJyunbi*J_CNT9 + jGen*J_CNT9 + jNyu*J_CNT9 - jSyutu*J_CNT9 - jhen*J_CNT9)/J_CNT9;

        txtRiron.innerHTML = "";
        txtRiron.innerHTML = cfChgNumToStr(jRiron , 1);
	
        //ｶﾝﾏ編集して戻す
        document.frmMeisai.txtJyunbi.value = cfChgNumToStr(jJyunbi , 1);
        document.frmMeisai.txtGen.value    = cfChgNumToStr(jGen , 1);
        document.frmMeisai.txtNyu.value    = cfChgNumToStr(jNyu , 1);
        document.frmMeisai.txtSyu.value    = cfChgNumToStr(jSyutu , 1);
        document.frmMeisai.txtHen.value    = cfChgNumToStr(jhen , 1);	
	
        //レジ残金・銀行入金額・入金後過不足・過不足を計算する
        if (afSetNyukin()==false){return false;}

        return true;
    }

    //レジ残金・銀行入金額・入金後過不足・過不足の計算処理
    function afSetNyukin(){

        //各項目からｶﾝﾏ編集をはずす
        //レジ残高
        if (afDeleteCanma(document.frmMeisai.txtRejiZan) == false){return false;}
        //銀行入金額
        if (afDeleteCanma(document.frmMeisai.txtGinnyu) == false){return false;}
        //繰越準備金
        if (afDeleteCanma(document.frmMeisai.txtKuri) == false){return false;}

        
        //計算処理
        var jKinsyuKei = cfChgStrToNum(txtKG.innerHTML);		//金種合計
        var jRejiZan   = document.frmMeisai.txtRejiZan.value;	//レジ残高
        var jGinnyu    = document.frmMeisai.txtGinnyu.value;	//銀行入金額
        var jKuri      = document.frmMeisai.txtKuri.value;		//繰越準備金
        var jRiron     = cfChgStrToNum(txtRiron.innerHTML);		//理論残高
        var jKabu      = document.frmMeisai.txtKabu.value;	    //過不足
        var jNyuKabu;	//入金後過不足
	
        //レジ残金
        var jZan = jRejiZan
        txtZan.innerHTML = "";
        txtZan.innerHTML = cfChgNumToStr(jZan , 1);
	
        //入金後過不足
        jNyuKabu = parseInt(jKinsyuKei*J_CNT9 - jGinnyu*J_CNT9 - jKuri*J_CNT9)/J_CNT9;
        txtNyukabu.innerHTML = "";
        txtNyukabu.innerHTML = cfChgNumToStr(jNyuKabu , 1);
        frmMeisai.hidNyugo.value = jNyuKabu;


        var jKeisanFlg       = document.frmMeisai.hidKeisanFlg.value;     // 計算ﾌﾗｸﾞ取得  
        var jhidDataExistFlg = document.frmMeisai.hidDataExistFlg.value;  // データ存在取得      
        var jtxtKabu         = document.frmMeisai.txtKabu.value;          // 過不足
        var jhidKabuCheck    = document.frmMeisai.hidKabuCheck.value;     // 過不足(手入力判定用)

        //過不足の入力値と過不足(手入力判定用)の値が違う場合、計算ﾌﾗｸﾞを0にする。
        if(jtxtKabu != jhidKabuCheck){
            jKeisanFlg = 0;
            document.frmMeisai.hidKeisanFlg.value = jKeisanFlg;
        }

        //過不足
        //データ存在ﾌﾗｸﾞが０かつ計算ﾌﾗｸﾞが１の時のみ計算する
        if(jKeisanFlg == "1" && jhidDataExistFlg == "0"){ 
            jKabu = parseInt(jRejiZan*J_CNT9 - jRiron*J_CNT9)/J_CNT9;
            document.frmMeisai.txtKabu.value         = cfChgNumToStr(jKabu , 1);		    //過不足
            //自動計算された場合、過不足(手入力判定用)も上書きする
            document.frmMeisai.hidKabuCheck.value    = cfChgNumToStr(jKabu , 1);		    
            if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
                document.getElementById("lblKabu").innerText = cfChgNumToStr(jKabu , 1);
            }
        }
        
        frmMeisai.hidKabu.value = jKabu;
        //ｶﾝﾏ編集して戻す
        document.frmMeisai.txtRejiZan.value = cfChgNumToStr(jRejiZan , 1);		//レジ残高
        document.frmMeisai.txtGinnyu.value  = cfChgNumToStr(jGinnyu , 1);		//銀行入金額
        document.frmMeisai.txtKuri.value    = cfChgNumToStr(jKuri , 1);		    //繰越準備金
	
        return true;
    }

    //銀行入金額 or レジ残高に金種合計金額を反映
    //vFlg:0 ⇒ 銀行入金額  /  vFlg:1 ⇒ レジ残高
    function afSetHanneiKinsyu(vFlg){

        //金種の合計計算処理
        if (afSetKinsyuGoukei()==false){return false;}
	
        var jKinsyuKei = txtKG.innerHTML	//金種合計
	
        if (vFlg == 0){
            //銀行入金額
            document.frmMeisai.txtGinnyu.value = jKinsyuKei;
            if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
                document.getElementById("lblGinnyu").innerText = jKinsyuKei;
            }
            afSetNyukin();
        }else{
            //レジ残高
            document.frmMeisai.txtRejiZan.value = jKinsyuKei;
            if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
                document.getElementById("lblRejiZan").innerText = jKinsyuKei;
            }
            afSetNyukin();
        }
    }

    //金種の計算処理
    function afSetKinsyu(vTxtObjct , vLblId , vKinsyu){

        //ｶﾝﾏ編集をはずす
        if (afDeleteCanma(vTxtObjct)==false){return false;}
	
        //金額計算
        var jKingaku;
        jKingaku = ( parseInt(vTxtObjct.value*J_CNT2) * vKinsyu ) / J_CNT2;

        vLblId.innerHTML = "";
        vLblId.innerHTML = cfChgNumToStr(jKingaku , 1);
	
        //金種合計を計算する
        if (afSetKinsyuGoukei()==false){return false;}

        return true;
    }

    //金種合計の計算処理
    function afSetKinsyuGoukei(){

        //数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
        if (afDeleteCanma(document.frmMeisai.txt10000)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt5000)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt2000)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt1000)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt500)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt100)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt50)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt10)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt5)==false){return false;}
        if (afDeleteCanma(document.frmMeisai.txt1)==false){return false;}
	
        var Manken  = document.frmMeisai.txt10000.value;
        var ftken   = document.frmMeisai.txt5000.value;
        var ttken   = document.frmMeisai.txt2000.value;
        var tken    = document.frmMeisai.txt1000.value;
        var fhken   = document.frmMeisai.txt500.value;
        var ohken   = document.frmMeisai.txt100.value;
        var fken    = document.frmMeisai.txt50.value;
        var tenken  = document.frmMeisai.txt10.value;
        var fiveken = document.frmMeisai.txt5.value;
        var oneken  = document.frmMeisai.txt1.value;
        var goukei;

        goukei = ( parseInt(Manken*J_CNT2)  * parseInt(10000) ) / J_CNT2
               + ( parseInt(ftken*J_CNT2)   * parseInt(5000) ) / J_CNT2
               + ( parseInt(ttken*J_CNT2)   * parseInt(2000) ) / J_CNT2
               + ( parseInt(tken*J_CNT2)    * parseInt(1000) ) / J_CNT2
               + ( parseInt(fhken*J_CNT2)   * parseInt(500) ) / J_CNT2
               + ( parseInt(ohken*J_CNT2)   * parseInt(100) ) / J_CNT2
               + ( parseInt(fken*J_CNT2)    * parseInt(50) ) / J_CNT2
               + ( parseInt(tenken*J_CNT2)  * parseInt(10) ) / J_CNT2
               + ( parseInt(fiveken*J_CNT2) * parseInt(5) ) / J_CNT2
               + ( parseInt(oneken*J_CNT2)  * parseInt(1) ) / J_CNT2

        txtKG.innerHTML = "";
        txtKG.innerHTML = cfChgNumToStr(goukei , 1);	//金種金額総計

        //ｶﾝﾏ編集して戻す
        document.frmMeisai.txt10000.value = cfChgNumToStr(Manken , 1);
        document.frmMeisai.txt5000.value  = cfChgNumToStr(ftken , 1);
        document.frmMeisai.txt2000.value  = cfChgNumToStr(ttken , 1);
        document.frmMeisai.txt1000.value  = cfChgNumToStr(tken , 1);
        document.frmMeisai.txt500.value   = cfChgNumToStr(fhken , 1);
        document.frmMeisai.txt100.value   = cfChgNumToStr(ohken , 1);
        document.frmMeisai.txt50.value    = cfChgNumToStr(fken , 1);
        document.frmMeisai.txt10.value    = cfChgNumToStr(tenken , 1);
        document.frmMeisai.txt5.value     = cfChgNumToStr(fiveken , 1);
        document.frmMeisai.txt1.value     = cfChgNumToStr(oneken , 1);
	
        //レジ残金・銀行入金額・入金後過不足・過不足を計算する
        if (afSetNyukin()==false){return false;}
	
        return true;
    }

    //ﾁｹｯﾄ金額合計のｾｯﾄ
    function afTicketSum(){
        var jIdx = 0;
        var jCount = document.frmMeisai.hidTicCnt.value;
        var jGoukei = 0;
        var jObject;

        if (jCount != -1){
            while(jIdx <= jCount){
                //項目からｶﾝﾏ編集をはずす
                jObject = document.frmMeisai.elements['txtTK' + jIdx]
                if (afDeleteCanma(jObject) == false){return false;}
                //計算
                jGoukei = parseInt(jGoukei*J_CNT9 + jObject.value*J_CNT9)/J_CNT9;
			
                //金額をｶﾝﾏ編集して戻す
                jObject.value = cfChgNumToStr(jObject.value , 1);
                jIdx++;
            }
            jGoukei = cfChgNumToStr(jGoukei , 1);
            txtTG.innerHTML = "";
            txtTG.innerHTML = jGoukei;
        }
	
        return true;
    }


    //★★★更新時入力ﾁｪｯｸ用関数★★★

    //数値ﾁｪｯｸ
    function afNumCheck(vObject , vKeta){

        //入力が無い場合、0をｾｯﾄ
        if (vObject.value == ''){vObject.value = 0;}
        //全角→半角へ
        csFuncToHankaku(vObject);
        //ｶﾝﾏ編集からｶﾝﾏをはずす
        if (cfChgStrToNum(vObject.value)==null){
            alert("正しい数値を入力してください");
            if(vObject.disabled == false){
                vObject.focus();
            }
            return false;
        }
        vObject.value = cfChgStrToNum(vObject.value);
        //数値ﾁｪｯｸ
        if (csFuncIsNumeric2(vObject , vKeta , 0)==false){
            afCanmaFormat(vObject);
            return false;
        }
	
        return true;
    }

    //軽減税率用項目計算ﾁｪｯｸ
    function afCalculationCheck(vObject,vObjectName,vFocusObject){

        vObject.innerHTML = cfChgStrToNum(vObject.innerHTML)
        if (vObject.innerHTML > 999999999 || vObject.innerHTML < -999999999){
            alert(vObjectName + "が9桁以内となるように標準税率分と軽減税率分を入力してください");
            vObject.innerHTML = cfChgNumToStr(vObject.innerHTML ,1);
            vFocusObject.focus();
            return false;
        }
        return true;
    }

    //ﾏｲﾅｽﾁｪｯｸ
    function afPluschk(vObject){

        //ｶﾝﾏ編集からｶﾝﾏをはずす
        vObject.value = cfChgStrToNum(vObject.value);
        //ﾏｲﾅｽ値ﾁｪｯｸ
        if(vObject.value < 0){
            return false;
        }
        return true;
    }

    //ﾁｹｯﾄ回数・金額の入力ﾁｪｯｸ
    function afTicketChk(){
        var jIdx = 0;
        var jCount = document.frmMeisai.hidTicCnt.value;
        var jObject;
        var jObject2
        var jKaisu;
        var jKingaku;

        while (jIdx <= jCount){
            //ﾁｹｯﾄ回数
            jObject = document.frmMeisai.elements['txtTM' + jIdx]
            if (afNumCheck(jObject , 6)==false){return false;}
            //ﾁｹｯﾄ金額
            jObject2 = document.frmMeisai.elements['txtTK' + jIdx]
            if (afNumCheck(jObject2 , 9)==false){return false;}

            //ﾁｪｯｸ用に値を変数にｾｯﾄ
            jKaisu   = jObject.value
            jKingaku = jObject2.value

            //ｶﾝﾏ編集して戻す
            jObject.value  = cfChgNumToStr(jObject.value , 1);
            jObject2.value = cfChgNumToStr(jObject2.value , 1);

            //ﾁｪｯｸ処理
            if ( (jKaisu != 0 && jKingaku == 0) || (jKaisu == 0 && jKingaku != 0) ){
                //回数と金額 片方のみ0の場合、ｴﾗｰ
                alert("チケット売上に入力ミスが存在します");
                jObject.focus();
                return false;
                break;
            }
            jIdx++;
        }
        return true;
    }

    //更新ﾎﾞﾀﾝ押下時入力ﾁｪｯｸ処理
    function afTourokuChk(){
	
        //各項目の入力ﾁｪｯｸ
        if (afNumCheck(document.frmMeisai.txtSouuri , 9)==false){return false;}			//総売上
        if (afNumCheck(document.frmMeisai.txtWaribiki , 9)==false){return false;}		//割引
        if (afNumCheck(document.frmMeisai.txtWaribikiKumi , 6)==false){return false;}	//割引組数
        if (afNumCheck(document.frmMeisai.txtNebikiKumi , 6)==false){return false;}		//値引組数
        if (afNumCheck(document.frmMeisai.txtNebiki , 9)==false){return false;}			//値引
        if (afNumCheck(document.frmMeisai.txtHansokuKumi , 6)==false){return false;}	//販促組数
        if (afNumCheck(document.frmMeisai.txtHansoku , 9)==false){return false;}		//販促券
        if (afNumCheck(document.frmMeisai.txtNewaribikiZei , 9)==false){return false;}	//値割引税
        if (afNumCheck(document.frmMeisai.txtService , 9)==false){return false;}		//ｻｰﾋﾞｽ料

        //純売上
        afSetUriage(<%=apintHasuu%>);
        txtJyunuri.innerHTML  = cfChgStrToNum(txtJyunuri.innerHTML)
        if (txtJyunuri.innerHTML>999999999 || txtJyunuri.innerHTML<-999999999){
            alert("純売上がｵｰﾊﾞｰﾌﾛｰしました");
            txtJyunuri.innerHTML = cfChgNumToStr(txtJyunuri.innerHTML ,1)
            return false;
        }
        if($("[name=hidUriageDate]").val() < $("[name=hidReducedTaxRateStartDate]").val()){
            if (afNumCheck(document.frmMeisai.txtSoto , 9)==false){return false;}		//外税対象売上
            if (afNumCheck(document.frmMeisai.txtUchi , 9)==false){return false;}		//内税対象売上
        }else{
            if (afNumCheck(document.frmMeisai.txtSotoStandard , 9)==false){return false;}       //外税対象売上(標準税率分)
            if (afNumCheck(document.frmMeisai.txtSotoReduce , 9)==false){return false;}		    //外税対象売上(軽減税率分)
            if (afNumCheck(document.frmMeisai.txtUchiStandard , 9)==false){return false;}	    //内税対象売上(標準税率分)
            if (afNumCheck(document.frmMeisai.txtUchiReduce , 9)==false){return false;}		    //内税対象売上(軽減税率分)

            //外税対象売上
            if (afCalculationCheck(lblSotoGoukei , '外税対象売上' , document.frmMeisai.txtSotoStandard)==false){return false;}		    
            
            //内税対象売上
            if (afCalculationCheck(lblUchiGoukei , '内税対象売上' , document.frmMeisai.txtUchiStandard)==false){return false;}		    
        }

        if (afNumCheck(document.frmMeisai.txtHika , 9)==false){return false;}		//非課税対象売上

        if($("[name=hidUriageDate]").val() < $("[name=hidReducedTaxRateStartDate]").val()){
            if (afNumCheck(document.frmMeisai.txtSyouhi , 9)==false){return false;}		//消費税
            if (afNumCheck(document.frmMeisai.txtUchiSyouhi , 9)==false){return false;}	//内税消費税
        }else{
            if (afNumCheck(document.frmMeisai.txtSyouhiStandard , 9)==false){return false;}	    //消費税(標準税率分)
            if (afNumCheck(document.frmMeisai.txtSyouhiReduce , 9)==false){return false;}	    //消費税(軽減税率分)
            if (afNumCheck(document.frmMeisai.txtUchiSyouhiStandard , 9)==false){return false;}	//内税消費税(標準税率分)
            if (afNumCheck(document.frmMeisai.txtUchiSyouhiReduce , 9)==false){return false;}	//内税消費税(軽減税率分)

            //消費税
            if (afCalculationCheck(lblSyouhiGoukei , '消費税' , document.frmMeisai.txtSyouhiStandard)==false){return false;}		    

            //内税消費税
            if (afCalculationCheck(lblUchiSyouhiGoukei , '内税消費税' , document.frmMeisai.txtUchiSyouhiStandard)==false){return false;}		    
        }

        if (afNumCheck(document.frmMeisai.txtKumi , 6)==false){return false;}		//組数
        if (afNumCheck(document.frmMeisai.txtKyaku , 6)==false){return false;}		//客数
        if (afNumCheck(document.frmMeisai.txtGenkumi , 6)==false){return false;}	//現金組数
        if (afNumCheck(document.frmMeisai.txtGen , 9)==false){return false;}		//現金金額
        if (afNumCheck(document.frmMeisai.txtCrekumi , 6)==false){return false;}	//クレジット組数
        if (afNumCheck(document.frmMeisai.txtCre , 9)==false){return false;}		//クレジット金額
        if (afNumCheck(document.frmMeisai.txtKinkumi , 6)==false){return false;}	//金券組数
        if (afNumCheck(document.frmMeisai.txtKin , 9)==false){return false;}		//金券金額
        if (afNumCheck(document.frmMeisai.txtCTAkumi , 6)==false){return false;}	//クーポン釣銭有り組数
        if (afNumCheck(document.frmMeisai.txtCTA , 9)==false){return false;}		//クーポン釣銭有り金額
        if (afNumCheck(document.frmMeisai.txtCTNkumi , 6)==false){return false;}	//クーポン釣銭無し組数
        if (afNumCheck(document.frmMeisai.txtCTN , 9)==false){return false;}		//クーポン釣銭無し金額
        if (afNumCheck(document.frmMeisai.txtKakekumi , 6)==false){return false;}	//掛売組数
        if (afNumCheck(document.frmMeisai.txtKake , 9)==false){return false;}		//掛売金額
        if (afNumCheck(document.frmMeisai.txtHasukumi , 6)==false){return false;}	//端数値引組数
        if (afNumCheck(document.frmMeisai.txtHasu , 9)==false){return false;}		//端数値引金額
        if (afNumCheck(document.frmMeisai.txtModoken , 6)==false){return false;}	//会計後一括取消件数
        if (afNumCheck(document.frmMeisai.txtModo , 9)==false){return false;}		//会計後一括取消金額
        if (afNumCheck(document.frmMeisai.txtTeiken , 6)==false){return false;}		//POSﾒﾆｭｰ取消件数
        if (afNumCheck(document.frmMeisai.txtTei , 9)==false){return false;}		//POSﾒﾆｭｰ取消金額
        if (afNumCheck(document.frmMeisai.txtJyunbi , 9)==false){return false;}		//準備金
        if (afNumCheck(document.frmMeisai.txtNyuken , 6)==false){return false;}		//入金件数
        if (afNumCheck(document.frmMeisai.txtNyu , 9)==false){return false;}		//入金金額
        if (afNumCheck(document.frmMeisai.txtSyuken , 6)==false){return false;}		//出金件数
        if (afNumCheck(document.frmMeisai.txtSyu , 9)==false){return false;}		//出金金額
        if (afNumCheck(document.frmMeisai.txtHenken , 6)==false){return false;}		//返金件数
        if (afNumCheck(document.frmMeisai.txtHen , 9)==false){return false;}		//返金金額
        if (afNumCheck(document.frmMeisai.txtRejiZan , 9)==false){return false;}	//レジ残高
        if (afNumCheck(document.frmMeisai.txtKabu , 9)==false){return false;}	    //過不足
	
        if (afNumCheck(document.frmMeisai.txtShiireJ , 9)==false){return false;}	//仕入準備金
        if (afNumCheck(document.frmMeisai.txtShiire , 9)==false){return false;}		//仕入金
        if (afNumCheck(document.frmMeisai.txtKuri , 9)==false){return false;}		//繰越準備金
        if (afNumCheck(document.frmMeisai.txtTuri , 9)==false){return false;}		//釣銭回収額
        if (afNumCheck(document.frmMeisai.txtGinnyu , 9)==false){return false;}		//銀行入金額

        if (afNumCheck(document.frmMeisai.txt10000 , 4)==false){return false;}		//金種10000
        if (afNumCheck(document.frmMeisai.txt5000 , 4)==false){return false;}		//金種5000
        if (afNumCheck(document.frmMeisai.txt2000 , 4)==false){return false;}		//金種2000
        if (afNumCheck(document.frmMeisai.txt1000 , 4)==false){return false;}		//金種1000
        if (afNumCheck(document.frmMeisai.txt500 , 4)==false){return false;}		//金種500
        if (afNumCheck(document.frmMeisai.txt100 , 4)==false){return false;}		//金種100
        if (afNumCheck(document.frmMeisai.txt50 , 4)==false){return false;}			//金種50
        if (afNumCheck(document.frmMeisai.txt10 , 4)==false){return false;}			//金種10
        if (afNumCheck(document.frmMeisai.txt5 , 4)==false){return false;}			//金種5
        if (afNumCheck(document.frmMeisai.txt1 , 5)==false){return false;}			//金種1
    
        if (afNumCheck(document.frmMeisai.txtHandyken , 6)==false){return false;}	    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
        if (afNumCheck(document.frmMeisai.txtHandy , 9)==false){return false;}		    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
        if (afNumCheck(document.frmMeisai.txtBeforeKaikeiken , 6)==false){return false;}//会計前一括取消件数
        if (afNumCheck(document.frmMeisai.txtBeforeKaikei , 9)==false){return false;}	//会計前一括取消金額

        //理論残高を再計算 ⇒ レジ残金・銀行入金額・入金後過不足・過不足の再計算
        afSetRiron();
        //金種合計を再計算 ⇒ レジ残金・銀行入金額・入金後過不足・過不足の再計算
        afSetKinsyuGoukei();


        //入金後過不足
        txtNyukabu.innerHTML = cfChgStrToNum(txtNyukabu.innerHTML)
        if (txtNyukabu.innerHTML > 999999999 || txtNyukabu.innerHTML < -999999999){
            alert("入金後過不足がｵｰﾊﾞｰﾌﾛｰしました");
            txtNyukabu.innerHTML = cfChgNumToStr(txtNyukabu.innerHTML ,1)
            return false;
        }


        //ﾁｹｯﾄ回数・金額
        if (afTicketChk()==false){return false;}

        if (afNumCheck(document.frmMeisai.txtHansokuTaishoUriage , 9)==false){return false;}	//販促対象売上
        if (afNumCheck(document.frmMeisai.txtTatekaeKin , 9)==false){return false;}				//立替金
        if (afNumCheck(document.frmMeisai.txtRyoshushoHakkouKingaku , 9)==false){return false;}	//領収証発行金額

        return true;

    }

    //入力ﾁｪｯｸが妥当でない場合、全ての項目をｶﾝﾏ編集に再ｾｯﾄ
    function asAllCanmaFormat(){

        afCanmaFormat(document.frmMeisai.txtSouuri)			//総売上
        afCanmaFormat(document.frmMeisai.txtWaribiki)		//割引
        afCanmaFormat(document.frmMeisai.txtWaribikiKumi)	//割引組数
        afCanmaFormat(document.frmMeisai.txtNebikiKumi)		//値引組数
        afCanmaFormat(document.frmMeisai.txtNebiki)			//値引
        afCanmaFormat(document.frmMeisai.txtHansokuKumi)	//販促組数
        afCanmaFormat(document.frmMeisai.txtHansoku)		//販促券
        afCanmaFormat(document.frmMeisai.txtNewaribikiZei)	//値割引税
        afCanmaFormat(document.frmMeisai.txtService)		//ｻｰﾋﾞｽ料

        txtJyunuri.innerHTML = cfChgStrToNum(txtJyunuri.innerHTML)
        txtJyunuri.innerHTML = cfChgNumToStr(txtJyunuri.innerHTML , 1)//純売上

        if($("[name=hidUriageDate]").val() < $("[name=hidReducedTaxRateStartDate]").val()){
            afCanmaFormat(document.frmMeisai.txtSoto)		//外税対象売上
            afCanmaFormat(document.frmMeisai.txtUchi)		//内税対象売上
            afCanmaFormat(document.frmMeisai.txtSyouhi)		//消費税
            afCanmaFormat(document.frmMeisai.txtUchiSyouhi)	//内税消費税
        }else{
            afCanmaFormat(document.frmMeisai.txtSotoStandard)		//外税対象売上(標準税率分)
            afCanmaFormat(document.frmMeisai.txtSotoReduce)		    //外税対象売上(軽減税率分)
            afCanmaFormat(document.frmMeisai.txtUchiStandard)		//内税対象売上(標準税率分)
            afCanmaFormat(document.frmMeisai.txtUchiReduce)	        //内税対象売上(軽減税率分)
            afCanmaFormat(document.frmMeisai.txtSyouhiStandard)		//消費税(標準税率分)
            afCanmaFormat(document.frmMeisai.txtSyouhiReduce)		//消費税(軽減税率分)
            afCanmaFormat(document.frmMeisai.txtUchiSyouhiStandard)	//内税消費税(標準税率分)
            afCanmaFormat(document.frmMeisai.txtUchiSyouhiReduce)	//内税消費税(軽減税率分)


            lblSotoGoukei.innerHTML = cfChgStrToNum(lblSotoGoukei.innerHTML)
            lblSotoGoukei.innerHTML = cfChgNumToStr(lblSotoGoukei.innerHTML , 1)              //外税対象売上
            lblUchiGoukei.innerHTML = cfChgStrToNum(lblUchiGoukei.innerHTML)
            lblUchiGoukei.innerHTML = cfChgNumToStr(lblUchiGoukei.innerHTML , 1)              //内税対象売上
            lblSyouhiGoukei.innerHTML = cfChgStrToNum(lblSyouhiGoukei.innerHTML)
            lblSyouhiGoukei.innerHTML = cfChgNumToStr(lblSyouhiGoukei.innerHTML , 1)          //消費税
            lblUchiSyouhiGoukei.innerHTML = cfChgStrToNum(lblUchiSyouhiGoukei.innerHTML)
            lblUchiSyouhiGoukei.innerHTML = cfChgNumToStr(lblUchiSyouhiGoukei.innerHTML , 1)  //内税消費税
        }

        afCanmaFormat(document.frmMeisai.txtHika)		//非課税対象売上
        afCanmaFormat(document.frmMeisai.txtKumi)		//組数
        afCanmaFormat(document.frmMeisai.txtKyaku)		//客数
        afCanmaFormat(document.frmMeisai.txtGenkumi)	//現金組数
        afCanmaFormat(document.frmMeisai.txtGen)		//現金金額
        afCanmaFormat(document.frmMeisai.txtCrekumi)	//クレジット組数
        afCanmaFormat(document.frmMeisai.txtCre)		//クレジット金額
        afCanmaFormat(document.frmMeisai.txtKinkumi)	//金券組数
        afCanmaFormat(document.frmMeisai.txtKin)		//金券金額
        afCanmaFormat(document.frmMeisai.txtCTAkumi)	//クーポン釣銭有り組数
        afCanmaFormat(document.frmMeisai.txtCTA)		//クーポン釣銭有り金額
        afCanmaFormat(document.frmMeisai.txtCTNkumi)	//クーポン釣銭無し組数
        afCanmaFormat(document.frmMeisai.txtCTN)		//クーポン釣銭無し金額
        afCanmaFormat(document.frmMeisai.txtKakekumi)	//掛売組数
        afCanmaFormat(document.frmMeisai.txtKake)		//掛売金額
        afCanmaFormat(document.frmMeisai.txtHasukumi)	//端数値引組数
        afCanmaFormat(document.frmMeisai.txtHasu)		//端数値引金額
        afCanmaFormat(document.frmMeisai.txtModoken)	//会計後一括取消件数
        afCanmaFormat(document.frmMeisai.txtModo)		//会計後一括取消金額
        afCanmaFormat(document.frmMeisai.txtTeiken)		//POSﾒﾆｭｰ取消件数
        afCanmaFormat(document.frmMeisai.txtTei)		//POSﾒﾆｭｰ取消金額
        afCanmaFormat(document.frmMeisai.txtJyunbi)		//準備金
        afCanmaFormat(document.frmMeisai.txtNyuken)		//入金件数
        afCanmaFormat(document.frmMeisai.txtNyu)		//入金金額
        afCanmaFormat(document.frmMeisai.txtSyuken)		//出金件数
        afCanmaFormat(document.frmMeisai.txtSyu)		//出金金額
        afCanmaFormat(document.frmMeisai.txtHenken)		//返金件数
        afCanmaFormat(document.frmMeisai.txtHen)		//返金金額
        afCanmaFormat(document.frmMeisai.txtRejiZan)	//レジ残高
        afCanmaFormat(document.frmMeisai.txtKabu)	    //過不足
	
        afCanmaFormat(document.frmMeisai.txtShiireJ)	//仕入準備金
        afCanmaFormat(document.frmMeisai.txtShiire)		//仕入金
        afCanmaFormat(document.frmMeisai.txtKuri)		//繰越準備金
        afCanmaFormat(document.frmMeisai.txtTuri)		//釣銭回収額
        afCanmaFormat(document.frmMeisai.txtGinnyu)		//銀行入金額

        afCanmaFormat(document.frmMeisai.txt10000)		//金種10000
        afCanmaFormat(document.frmMeisai.txt5000)		//金種5000
        afCanmaFormat(document.frmMeisai.txt2000)		//金種2000
        afCanmaFormat(document.frmMeisai.txt1000)		//金種1000
        afCanmaFormat(document.frmMeisai.txt500)		//金種500
        afCanmaFormat(document.frmMeisai.txt100)		//金種100
        afCanmaFormat(document.frmMeisai.txt50)			//金種50
        afCanmaFormat(document.frmMeisai.txt10)			//金種10
        afCanmaFormat(document.frmMeisai.txt5)			//金種5
        afCanmaFormat(document.frmMeisai.txt1)			//金種1
	
        afCanmaFormat(document.frmMeisai.txtHandyken)	    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
        afCanmaFormat(document.frmMeisai.txtHandy)		    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
        afCanmaFormat(document.frmMeisai.txtBeforeKaikeiken)//会計前一括取消件数
        afCanmaFormat(document.frmMeisai.txtBeforeKaikei)	//会計前一括取消金額

        //入金後過不足
        txtNyukabu.innerHTML = cfChgStrToNum(txtNyukabu.innerHTML)
        txtNyukabu.innerHTML = cfChgNumToStr(txtNyukabu.innerHTML ,1)

        //ﾁｹｯﾄ回数・金額
        var jIdx = 0;
        var jCount = document.frmMeisai.hidTicCnt.value;
        var jObject;
        var jObject2

        while (jIdx <= jCount){
            //ﾁｹｯﾄ回数
            jObject = document.frmMeisai.elements['txtTM' + jIdx]
            //ﾁｹｯﾄ金額
            jObject2 = document.frmMeisai.elements['txtTK' + jIdx]		
            afCanmaFormat(jObject);
            afCanmaFormat(jObject2);
            jIdx++;
        }
	
        afCanmaFormat(document.frmMeisai.txtHansokuTaishoUriage)	//販促対象売上
        afCanmaFormat(document.frmMeisai.txtTatekaeKin)				//立替金
        afCanmaFormat(document.frmMeisai.txtRyoshushoHakkouKingaku)	//領収証発行金額
    }

    //更新ﾎﾞﾀﾝ押下時ﾏｲﾅｽ値存在ﾁｪｯｸ処理
    function afMinusNotExists(){
	
        //各項目の入力ﾁｪｯｸ
        if (afPluschk(document.frmMeisai.txtSouuri)==false){return false;}		    //総売上
        if (afPluschk(document.frmMeisai.txtWaribikiKumi)==false){return false;}	//割引組数
        if (afPluschk(document.frmMeisai.txtWaribiki)==false){return false;}		//割引金額
        if (afPluschk(document.frmMeisai.txtNebikiKumi)==false){return false;}		//値引組数
        if (afPluschk(document.frmMeisai.txtNebiki)==false){return false;}		    //値引金額
        if (afPluschk(document.frmMeisai.txtHansokuKumi)==false){return false;}		//販促組数
        if (afPluschk(document.frmMeisai.txtHansoku)==false){return false;}		    //販促券
        if (afPluschk(document.frmMeisai.txtService)==false){return false;}		    //ｻｰﾋﾞｽ料

        if($("[name=hidUriageDate]").val() < $("[name=hidReducedTaxRateStartDate]").val()){
            if (afPluschk(document.frmMeisai.txtSoto)==false){return false;}		    //外税対象売上
            if (afPluschk(document.frmMeisai.txtUchi)==false){return false;}		    //内税対象売上
        }else{
            if (afPluschk(document.frmMeisai.txtSotoStandard)==false){return false;}		//外税対象売上(標準税率分)
            if (afPluschk(document.frmMeisai.txtSotoReduce)==false){return false;}		    //外税対象売上(軽減税率分)
            if (afPluschk(document.frmMeisai.txtUchiStandard)==false){return false;}		//内税対象売上(標準税率分)
            if (afPluschk(document.frmMeisai.txtUchiReduce)==false){return false;}		    //内税対象売上(軽減税率分)
        }

        if (afPluschk(document.frmMeisai.txtHika)==false){return false;}		    //非課税対象売上

        if($("[name=hidUriageDate]").val() < $("[name=hidReducedTaxRateStartDate]").val()){
            if (afPluschk(document.frmMeisai.txtSyouhi)==false){return false;}		    //消費税
            if (afPluschk(document.frmMeisai.txtUchiSyouhi)==false){return false;}		//内税消費税
        }else{
            if (afPluschk(document.frmMeisai.txtSyouhiStandard)==false){return false;}		//消費税(標準税率分)
            if (afPluschk(document.frmMeisai.txtSyouhiReduce)==false){return false;}		//消費税(軽減税率分)
            if (afPluschk(document.frmMeisai.txtUchiSyouhiStandard)==false){return false;}	//内税消費税(標準税率分)
            if (afPluschk(document.frmMeisai.txtUchiSyouhiReduce)==false){return false;}	//内税消費税(軽減税率分)
        }

        if (afPluschk(document.frmMeisai.txtNewaribikiZei)==false){return false;}	//値割引税
        if (afPluschk(document.frmMeisai.txtKumi)==false){return false;}		    //組数
        if (afPluschk(document.frmMeisai.txtKyaku)==false){return false;}		    //客数
        if (afPluschk(document.frmMeisai.txtGenkumi)==false){return false;}		    //現金件数
        if (afPluschk(document.frmMeisai.txtGen)==false){return false;}			    //現金金額
        if (afPluschk(document.frmMeisai.txtCrekumi)==false){return false;}		    //クレジット件数
        if (afPluschk(document.frmMeisai.txtCre)==false){return false;}			    //クレジット金額
        if (afPluschk(document.frmMeisai.txtKinkumi)==false){return false;}		    //金券件数
        if (afPluschk(document.frmMeisai.txtKin)==false){return false;}			    //金券金額
        if (afPluschk(document.frmMeisai.txtCTAkumi)==false){return false;}		    //クーポン釣銭有り件数
        if (afPluschk(document.frmMeisai.txtCTA)==false){return false;}			    //クーポン釣銭有り金額
        if (afPluschk(document.frmMeisai.txtCTNkumi)==false){return false;}		    //クーポン釣銭無し件数
        if (afPluschk(document.frmMeisai.txtCTN)==false){return false;}			    //クーポン釣銭無し金額
        if (afPluschk(document.frmMeisai.txtKakekumi)==false){return false;}		//掛売件数
        if (afPluschk(document.frmMeisai.txtKake)==false){return false;}		    //掛売金額
        if (afPluschk(document.frmMeisai.txtHasukumi)==false){return false;}		//端数値引件数
        if (afPluschk(document.frmMeisai.txtHasu)==false){return false;}		    //端数値引金額
        if (afPluschk(document.frmMeisai.txtModoken)==false){return false;}		    //会計後一括取消件数
        if (afPluschk(document.frmMeisai.txtModo)==false){return false;}		    //会計後一括取消金額
        if (afPluschk(document.frmMeisai.txtTeiken)==false){return false;}		    //POSﾒﾆｭｰ取消件数
        if (afPluschk(document.frmMeisai.txtTei)==false){return false;}			    //POSﾒﾆｭｰ取消金額
        if (afPluschk(document.frmMeisai.txtJyunbi)==false){return false;}		    //準備金
        if (afPluschk(document.frmMeisai.txtNyuken)==false){return false;}		    //入金件数
        if (afPluschk(document.frmMeisai.txtNyu)==false){return false;}			    //入金金額
        if (afPluschk(document.frmMeisai.txtSyuken)==false){return false;}		    //出金件数
        if (afPluschk(document.frmMeisai.txtSyu)==false){return false;}			    //出金金額
        if (afPluschk(document.frmMeisai.txtHenken)==false){return false;}		    //返金件数
        if (afPluschk(document.frmMeisai.txtHen)==false){return false;}			    //返金金額
        if (afPluschk(document.frmMeisai.txtRejiZan)==false){return false;}		    //レジ残高
        if (afPluschk(document.frmMeisai.txtKabu)==false){return false;}		    //過不足
        if (afPluschk(document.frmMeisai.txtShiireJ)==false){return false;}		    //仕入準備金
        if (afPluschk(document.frmMeisai.txtShiire)==false){return false;}		    //仕入金
        if (afPluschk(document.frmMeisai.txtKuri)==false){return false;}		    //繰越準備金
        if (afPluschk(document.frmMeisai.txtTuri)==false){return false;}		    //釣銭回収額
        if (afPluschk(document.frmMeisai.txtGinnyu)==false){return false;}		    //銀行入金額
        if (afPluschk(document.frmMeisai.txt10000)==false){return false;}		    //金種10000
        if (afPluschk(document.frmMeisai.txt5000)==false){return false;}		    //金種5000
        if (afPluschk(document.frmMeisai.txt2000)==false){return false;}		    //金種2000
        if (afPluschk(document.frmMeisai.txt1000)==false){return false;}		    //金種1000
        if (afPluschk(document.frmMeisai.txt500)==false){return false;}			    //金種500
        if (afPluschk(document.frmMeisai.txt100)==false){return false;}			    //金種100
        if (afPluschk(document.frmMeisai.txt50)==false){return false;}			    //金種50
        if (afPluschk(document.frmMeisai.txt10)==false){return false;}			    //金種10
        if (afPluschk(document.frmMeisai.txt5)==false){return false;}			    //金種5
        if (afPluschk(document.frmMeisai.txt1)==false){return false;}			    //金種1

        if (afPluschk(document.frmMeisai.txtHandyken)==false){return false;}		//ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
        if (afPluschk(document.frmMeisai.txtHandy)==false){return false;}		    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
        if (afPluschk(document.frmMeisai.txtBeforeKaikeiken)==false){return false;} //会計前一括取消件数
        if (afPluschk(document.frmMeisai.txtBeforeKaikei)==false){return false;}	//会計前一括取消金額

        //ﾁｹｯﾄ回数・金額
        var jIdx = 0;
        var jCount = document.frmMeisai.hidTicCnt.value;
        while (jIdx <= jCount){
            //ﾁｹｯﾄ回数
            if (afPluschk(document.frmMeisai.elements['txtTM' + jIdx])==false){return false;}
            //ﾁｹｯﾄ金額
            if (afPluschk(document.frmMeisai.elements['txtTK' + jIdx])==false){return false;}
            jIdx++;
        }

        if (afPluschk(document.frmMeisai.txtHansokuTaishoUriage)==false){return false;}	    //販促対象売上
        if (afPluschk(document.frmMeisai.txtTatekaeKin)==false){return false;}		        //立替金
        if (afPluschk(document.frmMeisai.txtRyoshushoHakkouKingaku)==false){return false;}	//領収証発行金額

        return true;
    }

    //-->
</script>
<%
End Sub
%>