<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 検索画面用JavaScript
'*  備考        : 
'*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

%>

<%
Sub asMeisaiJavaScript()
'************************************************************************
'*  関数名      : Sub asMeisaiJavaScript()
'*  機能概要    : 明細画面のJavaScript作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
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
    var apintHasuu = <%cwStr(apintHasuu)%>;
    var apintReducedTaxRateFlg = <%cwStr(apintReducedTaxRateFlg)%>;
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
            if ($("#lblSouuri").hasClass("labelnumberArea")) {
                //lblSouuriのClassがlabel用のクラスだった場合、ソフトウェアキーボードをセットしない
                return;
            }
            var xOption;
            var xMaxTop = window.innerHeight - 350;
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
            <%'純売上'%>
            apInputNumber.addInput("lblJyunuri", xCreateOption("Jyunuri", 9, "純売上"));
            if (apintReducedTaxRateFlg == 0) {
                <%'外税対象売上'%>
                apInputNumber.addInput("lblSoto", xCreateOption("Soto", 9, "外税対象売上"));
                <%'内税対象売上'%>
                apInputNumber.addInput("lblUchi", xCreateOption("Uchi", 9, "内税対象売上"));
                <%'消費税'%>
                apInputNumber.addInput("lblSyouhi", xCreateOption("Syouhi", 9, "消費税"));
                <%'内税消費税'%>
                apInputNumber.addInput("lblUchiSyouhi", xCreateOption("UchiSyouhi", 9, "内税消費税"));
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
            <%'入金後過不足'%>
            apInputNumber.addInput("lblNyukabu", xCreateOption("Nyukabu", 9, "入金後過不足"));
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
            <%'販促対象売上'%>
            apInputNumber.addInput("lblHansokuTaishoUriage", xCreateOption("HansokuTaishoUriage", 9, "販促対象売上"));
            <%'立替金'%>
            apInputNumber.addInput("lblTatekaeKin", xCreateOption("TatekaeKin", 9, "立替金"));
            <%'領収証発行金額'%>
            apInputNumber.addInput("lblRyoshushoHakkouKingaku", xCreateOption("RyoshushoHakkouKingaku", 9, "領収証発行金額"));
            <%'外税対象売上_標準税率分'%>
            apInputNumber.addInput("lblSotoStandard", xCreateOption("SotoStandard", 9, "外税対象売上_標準税率分"));
            <%'外税対象売上_軽減税率分'%>
            apInputNumber.addInput("lblSotoReduced", xCreateOption("SotoReduced", 9, "外税対象売上_軽減税率分"));
            <%'内税対象売上_標準税率分'%>
            apInputNumber.addInput("lblUchiStandard", xCreateOption("UchiStandard", 9, "内税対象売上_標準税率分"));
            <%'内税対象売上_軽減税率分'%>
            apInputNumber.addInput("lblUchiReduced", xCreateOption("UchiReduced", 9, "内税対象売上_軽減税率分"));
            <%'消費税_標準税率分'%>
            apInputNumber.addInput("lblSyouhiStandard", xCreateOption("SyouhiStandard", 9, "消費税_標準税率分"));
            <%'消費税_軽減税率分'%>
            apInputNumber.addInput("lblSyouhiReduced", xCreateOption("SyouhiReduced", 9, "消費税_軽減税率分"));
            <%'内税消費税_標準税率分'%>
            apInputNumber.addInput("lblUchiSyouhiStandard", xCreateOption("UchiSyouhiStandard", 9, "内税消費税_標準税率分"));
            <%'内税消費税_軽減税率分'%>
            apInputNumber.addInput("lblUchiSyouhiReduced", xCreateOption("UchiSyouhiReduced", 9, "内税消費税_軽減税率分"));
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
    '*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
    '*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
    '************************************************************************
    %>
    function afFuncValidate(vKey) {
        return function() {
            switch (vKey) {
                case "Souuri":
                case "Waribiki":
                case "Nebiki":
                case "Hansoku":              
                case "Hasu":
                    afSetUriage(apintHasuu);
                    break;
                case "Syouhi":
                case "Jyunuri":
                    if (apintReducedTaxRateFlg) {
                        afSetGoukeiReduced();
                    } else {
                        afSetGoukei();
                    }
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
                case "SotoReduced":
                    afSetSumSoto();
                    break;
                case "UchiStandard":
                case "UchiReduced":
                    afSetSumUchi();
                    break;
                case "SyouhiStandard":
                case "SyouhiReduced":
                    afSetSumSyouhi();
                    break;
                case "UchiSyouhiStandard":
                case "UchiSyouhiReduced":
                    afSetSumUchiSyouhi();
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
    function afDeleteCanma(vObject){
        vObject.value = vObject.value.split(",").join("");
        //入力が無い場合、処理を抜ける
        if (afBlankCheck(vObject)==false){return true;}

        //全角→半角へ
        csFuncToHankaku(vObject);
        //ｶﾝﾏ編集からｶﾝﾏをはずす
        if (cfChgStrToNum(vObject.value)==null){return false;}
        vObject.value = cfChgStrToNum(vObject.value);

        return true;
    }

    //数値ﾁｪｯｸ & ｶﾝﾏ編集　※入力ﾁｪｯｸは行わない
    function afCanmaFormat(vObject){

        //入力が無い場合、処理を抜ける
        if (afBlankCheck(vObject)==false){return true;}

        if (afDeleteCanma(vObject)==false){return false;}
        if (cfEqDeviceType(G_CON_DEVICE_PC)) {
            vObject.value = cfChgNumToStr(vObject.value , 1);
        } else {
            $("#lbl" + vObject.id.substring(3)).text(cfNumericToCommaString(vObject.value));
        }
        return true;
    }

    //テキスト入力されたスペースの削除と空白チェック			
    function afBlankCheck(vObject){

        //両側半角全角スペースを削除		
        var xValue = vObject.value;			
        while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}			
        while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}			
        vObject.value = xValue			
        			
        //入力が無い場合：false			
        if (vObject.value == ''){return false;}			
        			
        return true			
    			
    }	

    //値引後売上のｾｯﾄ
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
        //端数値引
        if (afDeleteCanma(document.frmMeisai.txtHasu) == false){return false;}

        //計算用数値をｾｯﾄ
        var jSouuri   = afGetCalculationForNumerical(document.frmMeisai.txtSouuri);
        var jWaribiki = afGetCalculationForNumerical(document.frmMeisai.txtWaribiki);
        var jNebiki   = afGetCalculationForNumerical(document.frmMeisai.txtNebiki);
        var jHansoku  = afGetCalculationForNumerical(document.frmMeisai.txtHansoku);
        var jHasu     = afGetCalculationForNumerical(document.frmMeisai.txtHasu);
        var jNebikigo;

        //端数値引区分による判断により、値引後売上を算出
        if (xHasu==0){
            jNebikigo = parseInt(jSouuri*J_CNT9 - jWaribiki*J_CNT9 - jNebiki*J_CNT9 - jHansoku*J_CNT9)/J_CNT9;				    //値引後売上
        }else{
            jNebikigo = parseInt(jSouuri*J_CNT9 - jWaribiki*J_CNT9 - jNebiki*J_CNT9 - jHansoku*J_CNT9 - jHasu*J_CNT9)/J_CNT9;	//値引後売上(-端数値引)
        }

        //値引後売上をｾｯﾄ
        txtNebikigo.innerHTML = cfChgNumToStr(jNebikigo , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtSouuri);
        afCanmaFormat(document.frmMeisai.txtWaribiki);
        afCanmaFormat(document.frmMeisai.txtNebiki);
        afCanmaFormat(document.frmMeisai.txtHansoku);
        afCanmaFormat(document.frmMeisai.txtHasu);
	
        //合計をｾｯﾄ
        if (afSetGoukei()==false){return false;}
	
        return true;
    }

    //合計のｾｯﾄ
    function afSetGoukei(){

        //各項目からｶﾝﾏ編集をはずす
        //純売上
        if (afDeleteCanma(document.frmMeisai.txtJyunuri) == false){return false;}
        //消費税
        if (afDeleteCanma(document.frmMeisai.txtSyouhi) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jJyunuri = afGetCalculationForNumerical(document.frmMeisai.txtJyunuri);
        var jSyouhi  = afGetCalculationForNumerical(document.frmMeisai.txtSyouhi);
        var jGoukei;
	
        //合計を算出（値割引税は合計に含まない）
        jGoukei = parseInt(jJyunuri*J_CNT9 + jSyouhi*J_CNT9)/J_CNT9;
	
        //合計をｾｯﾄ
        txtGoukei.innerHTML = "";
        txtGoukei.innerHTML = cfChgNumToStr(jGoukei , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtJyunuri);
        afCanmaFormat(document.frmMeisai.txtSyouhi);
	
        return true;
    }

    //現金売上のｾｯﾄ
    function afGenkin(){

        //項目からｶﾝﾏ編集をはずす
        //現金金額
        if (afDeleteCanma(document.frmMeisai.txtGen) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jGenkin = afGetCalculationForNumerical(frmMeisai.txtGen);
        
        //現金売上をｾｯﾄ
        txtGenuri.innerHTML = "";
        txtGenuri.innerHTML = cfChgNumToStr(jGenkin , 1);
	
        afSetRiron();
    }

    //理論残高のｾｯﾄ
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
	
        //計算用数値をｾｯﾄ
        var jJyunbi = afGetCalculationForNumerical(frmMeisai.txtJyunbi);
        var jGen    = afGetCalculationForNumerical(frmMeisai.txtGen);
        var jNyu    = afGetCalculationForNumerical(frmMeisai.txtNyu);
        var jSyutu  = afGetCalculationForNumerical(frmMeisai.txtSyu);
        var jhen    = afGetCalculationForNumerical(frmMeisai.txtHen);
        var jRiron;

        //理論残高を算出
        jRiron = parseInt(jJyunbi*J_CNT9 + jGen*J_CNT9 + jNyu*J_CNT9 - jSyutu*J_CNT9 - jhen*J_CNT9)/J_CNT9;

        //理論残高をｾｯﾄ
        txtRiron.innerHTML = "";
        txtRiron.innerHTML = cfChgNumToStr(jRiron , 1);
	
        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtJyunbi);
        afCanmaFormat(document.frmMeisai.txtGen);
        afCanmaFormat(document.frmMeisai.txtNyu);
        afCanmaFormat(document.frmMeisai.txtSyu);
        afCanmaFormat(document.frmMeisai.txtHen);	
	
        //レジ残金・銀行入金額を計算する
        if (afSetNyukin()==false){return false;}

        return true;
    }

    //レジ残金・銀行入金額の計算処理
    function afSetNyukin(){

        //項目からｶﾝﾏ編集をはずす
        //レジ残高
        if (afDeleteCanma(document.frmMeisai.txtRejiZan) == false){return false;}

        //計算用数値をｾｯﾄ
        var jRejiZan   = afGetCalculationForNumerical(document.frmMeisai.txtRejiZan);
	
        //レジ残金をｾｯﾄ
        txtZan.innerHTML = "";
        txtZan.innerHTML = cfChgNumToStr(jRejiZan , 1);
		
        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtRejiZan);		//レジ残高
        afCanmaFormat(document.frmMeisai.txtGinnyu);		//銀行入金額
	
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
            afSetNyukin();
        }else{
            //レジ残高
            document.frmMeisai.txtRejiZan.value = jKinsyuKei;
            afSetNyukin();
        }
    }

    //金種の計算処理
    function afSetKinsyu(vTxtObjct , vLblId , vKinsyu){

        //ｶﾝﾏ編集をはずす
        if (afDeleteCanma(vTxtObjct)==false){return false;}

        //計算用数値をｾｯﾄ
        var jKinsyu = afGetCalculationForNumerical(vTxtObjct);
        var jKingaku;

        //金額計算
        jKingaku = ( parseInt(jKinsyu * J_CNT2) * vKinsyu ) / J_CNT2;

        vLblId.innerHTML = "";
        vLblId.innerHTML = cfChgNumToStr(jKingaku , 1);
	
        //金種合計を計算する
        if (afSetKinsyuGoukei()==false){return false;}

        return true;
    }

    //金種合計の計算処理
    function afSetKinsyuGoukei(){

        ////各項目からｶﾝﾏ編集をはずす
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
	
        //計算用数値をｾｯﾄ
        var Manken  = afGetCalculationForNumerical(document.frmMeisai.txt10000);
        var ftken   = afGetCalculationForNumerical(document.frmMeisai.txt5000);
        var ttken   = afGetCalculationForNumerical(document.frmMeisai.txt2000);
        var tken    = afGetCalculationForNumerical(document.frmMeisai.txt1000);
        var fhken   = afGetCalculationForNumerical(document.frmMeisai.txt500);
        var ohken   = afGetCalculationForNumerical(document.frmMeisai.txt100);
        var fken    = afGetCalculationForNumerical(document.frmMeisai.txt50);
        var tenken  = afGetCalculationForNumerical(document.frmMeisai.txt10);
        var fiveken = afGetCalculationForNumerical(document.frmMeisai.txt5);
        var oneken  = afGetCalculationForNumerical(document.frmMeisai.txt1);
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
        afCanmaFormat(document.frmMeisai.txt10000);
        afCanmaFormat(document.frmMeisai.txt5000);
        afCanmaFormat(document.frmMeisai.txt2000);
        afCanmaFormat(document.frmMeisai.txt1000);
        afCanmaFormat(document.frmMeisai.txt500);
        afCanmaFormat(document.frmMeisai.txt100);
        afCanmaFormat(document.frmMeisai.txt50);
        afCanmaFormat(document.frmMeisai.txt10);
        afCanmaFormat(document.frmMeisai.txt5);
        afCanmaFormat(document.frmMeisai.txt1);
	
        //レジ残金・銀行入金額を計算する
        if (afSetNyukin()==false){return false;}
	
        return true;
    }
    
    //外税対象売上(軽減税率開始日以降)の計算処理
    function afSetSumSoto(){

        //各項目からｶﾝﾏ編集をはずす
        //標準税率分
        if (afDeleteCanma(document.frmMeisai.txtSotoStandard) == false){return false;}
        //軽減税率分
        if (afDeleteCanma(document.frmMeisai.txtSotoReduced) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jStandard = afGetCalculationForNumerical(document.frmMeisai.txtSotoStandard) - 0;
        var jReduced = afGetCalculationForNumerical(document.frmMeisai.txtSotoReduced) - 0;
        var jSum;
	
        //合計を算出
        jSum = jStandard + jReduced;
	
        //合計をｾｯﾄ
        lblSumSoto.innerHTML = "";
        lblSumSoto.innerHTML = cfChgNumToStr(jSum , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtSotoStandard);
        afCanmaFormat(document.frmMeisai.txtSotoReduced);
	
        return true;
    }
    
    //内税対象売上(軽減税率開始日以降)の計算処理
    function afSetSumUchi(){

        //各項目からｶﾝﾏ編集をはずす
        //標準税率分
        if (afDeleteCanma(document.frmMeisai.txtUchiStandard) == false){return false;}
        //軽減税率分
        if (afDeleteCanma(document.frmMeisai.txtUchiReduced) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jStandard = afGetCalculationForNumerical(document.frmMeisai.txtUchiStandard) - 0;
        var jReduced = afGetCalculationForNumerical(document.frmMeisai.txtUchiReduced) - 0;
        var jSum;
	
        //合計を算出
        jSum = jStandard + jReduced;
	
        //合計をｾｯﾄ
        lblSumUchi.innerHTML = "";
        lblSumUchi.innerHTML = cfChgNumToStr(jSum , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtUchiStandard);
        afCanmaFormat(document.frmMeisai.txtUchiReduced);
	
        return true;
    }
    
    //消費税(軽減税率開始日以降)の計算処理
    function afSetSumSyouhi(){

        //各項目からｶﾝﾏ編集をはずす
        //標準税率分
        if (afDeleteCanma(document.frmMeisai.txtSyouhiStandard) == false){return false;}
        //軽減税率分
        if (afDeleteCanma(document.frmMeisai.txtSyouhiReduced) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jStandard = afGetCalculationForNumerical(document.frmMeisai.txtSyouhiStandard) - 0;
        var jReduced = afGetCalculationForNumerical(document.frmMeisai.txtSyouhiReduced) - 0;
        var jSum;
	
        //合計(消費税)を算出
        jSum = jStandard + jReduced;
	
        //合計(消費税)をｾｯﾄ
        lblSumSyouhi.innerHTML = "";
        lblSumSyouhi.innerHTML = cfChgNumToStr(jSum , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtSyouhiStandard);
        afCanmaFormat(document.frmMeisai.txtSyouhiReduced);
	
        //合計(軽減税率開始日以降)のｾｯﾄ
        afSetGoukeiReduced();

        return true;
    }
    
    //内消費税(軽減税率開始日以降)の計算処理
    function afSetSumUchiSyouhi(){

        //各項目からｶﾝﾏ編集をはずす
        //標準税率分
        if (afDeleteCanma(document.frmMeisai.txtUchiSyouhiStandard) == false){return false;}
        //軽減税率分
        if (afDeleteCanma(document.frmMeisai.txtUchiSyouhiReduced) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jStandard = afGetCalculationForNumerical(document.frmMeisai.txtUchiSyouhiStandard) - 0;
        var jReduced = afGetCalculationForNumerical(document.frmMeisai.txtUchiSyouhiReduced) - 0;
        var jSum;
	
        //合計を算出
        jSum = jStandard + jReduced;
	
        //合計をｾｯﾄ
        lblSumUchiSyouhi.innerHTML = "";
        lblSumUchiSyouhi.innerHTML = cfChgNumToStr(jSum , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtUchiSyouhiStandard);
        afCanmaFormat(document.frmMeisai.txtUchiSyouhiReduced);
	
        return true;
    }
    
    //合計(軽減税率開始日以降)のｾｯﾄ
    function afSetGoukeiReduced(){

        //各項目からｶﾝﾏ編集をはずす
        //純売上
        if (afDeleteCanma(document.frmMeisai.txtJyunuri) == false){return false;}
        //標準税率分(消費税)
        if (afDeleteCanma(document.frmMeisai.txtSyouhiStandard) == false){return false;}
        //軽減税率分(消費税)
        if (afDeleteCanma(document.frmMeisai.txtSyouhiReduced) == false){return false;}
	
        //計算用数値をｾｯﾄ
        var jJyunuri = afGetCalculationForNumerical(document.frmMeisai.txtJyunuri);
        var jStandard  = afGetCalculationForNumerical(document.frmMeisai.txtSyouhiStandard) - 0;
        var jReduced  = afGetCalculationForNumerical(document.frmMeisai.txtSyouhiReduced) - 0;
        var jSyouhi = jStandard + jReduced;
        var jGoukei;
	
        //合計を算出（値割引税は合計に含まない）
        jGoukei = parseInt(jJyunuri*J_CNT9 + jSyouhi*J_CNT9)/J_CNT9;
	
        //合計をｾｯﾄ
        txtGoukei.innerHTML = "";
        txtGoukei.innerHTML = cfChgNumToStr(jGoukei , 1);

        //ｶﾝﾏ編集して戻す
        afCanmaFormat(document.frmMeisai.txtJyunuri);
        afCanmaFormat(document.frmMeisai.txtSyouhiStandard);
        afCanmaFormat(document.frmMeisai.txtSyouhiReduced);
	
        return true;
    }

    //計算用数値を取得
    function afGetCalculationForNumerical(vObject){

        //計算用数値をｾｯﾄ
        var jValue = vObject.value;

        //計算用数値が空白の場合は、0をセット
        if(jValue == ''){jValue = 0;}

        return jValue;

    }    

    //★★★更新時入力ﾁｪｯｸ用関数★★★

    //数値ﾁｪｯｸ
    function afNumCheck(vObject , vKeta){

        //ｶﾝﾏ編集からｶﾝﾏをはずす & 数値チェック（入力なしはチェックOK）
        if(afDeleteCanma(vObject)==false){
            alert("正しい数値を入力してください");
            if(vObject.disabled == false){
                vObject.focus();
            }
            return false;
        }

        //数値ﾁｪｯｸ（桁チェック）
        if (csFuncIsNumeric2(vObject , vKeta , 0)==false){
            afCanmaFormat(vObject);
            return false;
        }
	
        return true;
    }

    //ﾏｲﾅｽﾁｪｯｸ
    function afPluschk(vObject){

        //ｶﾝﾏ編集からｶﾝﾏをはずす（事前に数値チェック済みなので必ず数値となる）
        afDeleteCanma(vObject);
        //ﾏｲﾅｽ値ﾁｪｯｸ
        if(vObject.value < 0){
            return false;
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
        if (afNumCheck(document.frmMeisai.txtJyunuri , 9)==false){return false;}		//純売上
        
        if (apintReducedTaxRateFlg) {
            //軽減税率対応時
            if (afNumCheck(document.frmMeisai.txtSotoStandard , 9)==false){return false;}   //標準税率分(外税対象売上)
            if (afNumCheck(document.frmMeisai.txtSotoReduced  , 9)==false){return false;}   //軽減税率分(外税対象売上)
            if ((document.frmMeisai.txtSotoStandard.value-0) + (document.frmMeisai.txtSotoReduced.value-0) > 999999999) {
                alert("外税対象売上が9桁以内となるように標準税率分と軽減税率分を入力してください。");
                document.frmMeisai.txtSotoStandard.focus();
                return false;
            }
            if (afNumCheck(document.frmMeisai.txtUchiStandard , 9)==false){return false;}   //標準税率分(内税対象売上)
            if (afNumCheck(document.frmMeisai.txtUchiReduced  , 9)==false){return false;}   //軽減税率分(内税対象売上)
            if ((document.frmMeisai.txtUchiStandard.value-0) + (document.frmMeisai.txtUchiReduced.value-0) > 999999999) {
                alert("内税対象売上が9桁以内となるように標準税率分と軽減税率分を入力してください。");
                document.frmMeisai.txtUchiStandard.focus();
                return false;
            }
            if (afNumCheck(document.frmMeisai.txtSyouhiStandard , 9)==false){return false;} //標準税率分(消費税)
            if (afNumCheck(document.frmMeisai.txtSyouhiReduced  , 9)==false){return false;} //軽減税率分(消費税)
            if ((document.frmMeisai.txtSyouhiStandard.value-0) + (document.frmMeisai.txtSyouhiReduced.value-0) > 999999999) {
                alert("消費税が9桁以内となるように標準税率分と軽減税率分を入力してください。");
                document.frmMeisai.txtSyouhiStandard.focus();
                return false;
            }
            if (afNumCheck(document.frmMeisai.txtUchiSyouhiStandard , 9)==false){return false;} //標準税率分(内税消費税)
            if (afNumCheck(document.frmMeisai.txtUchiSyouhiReduced  , 9)==false){return false;} //軽減税率分(内税消費税)
            if ((document.frmMeisai.txtUchiSyouhiStandard.value-0) + (document.frmMeisai.txtUchiSyouhiReduced.value-0) > 999999999) {
                alert("内税消費税が9桁以内となるように標準税率分と軽減税率分を入力してください。");
                document.frmMeisai.txtUchiSyouhiStandard.focus();
                return false;
            }
        } else {
            //軽減税率対応前
            if (afNumCheck(document.frmMeisai.txtSoto , 9)==false){return false;}		    //外税対象売上
            if (afNumCheck(document.frmMeisai.txtUchi , 9)==false){return false;}		    //内税対象売上
            if (afNumCheck(document.frmMeisai.txtSyouhi , 9)==false){return false;}		    //消費税
            if (afNumCheck(document.frmMeisai.txtUchiSyouhi , 9)==false){return false;}	    //内税消費税
        }

        if (afNumCheck(document.frmMeisai.txtHika , 9)==false){return false;}		    //非課税対象売上
        if (afNumCheck(document.frmMeisai.txtKumi , 6)==false){return false;}		    //組数
        if (afNumCheck(document.frmMeisai.txtKyaku , 6)==false){return false;}		    //客数
        if (afNumCheck(document.frmMeisai.txtGenkumi , 6)==false){return false;}	    //現金組数
        if (afNumCheck(document.frmMeisai.txtGen , 9)==false){return false;}		    //現金金額
        if (afNumCheck(document.frmMeisai.txtCrekumi , 6)==false){return false;}	    //クレジット組数
        if (afNumCheck(document.frmMeisai.txtCre , 9)==false){return false;}		    //クレジット金額
        if (afNumCheck(document.frmMeisai.txtKinkumi , 6)==false){return false;}	    //金券組数
        if (afNumCheck(document.frmMeisai.txtKin , 9)==false){return false;}		    //金券金額
        if (afNumCheck(document.frmMeisai.txtCTAkumi , 6)==false){return false;}	    //クーポン釣銭有り組数
        if (afNumCheck(document.frmMeisai.txtCTA , 9)==false){return false;}		    //クーポン釣銭有り金額
        if (afNumCheck(document.frmMeisai.txtCTNkumi , 6)==false){return false;}	    //クーポン釣銭無し組数
        if (afNumCheck(document.frmMeisai.txtCTN , 9)==false){return false;}		    //クーポン釣銭無し金額
        if (afNumCheck(document.frmMeisai.txtKakekumi , 6)==false){return false;}	    //掛売組数
        if (afNumCheck(document.frmMeisai.txtKake , 9)==false){return false;}		    //掛売金額
        if (afNumCheck(document.frmMeisai.txtHasukumi , 6)==false){return false;}	    //端数値引組数
        if (afNumCheck(document.frmMeisai.txtHasu , 9)==false){return false;}		    //端数値引金額
        if (afNumCheck(document.frmMeisai.txtModoken , 6)==false){return false;}	    //会計後一括取消件数
        if (afNumCheck(document.frmMeisai.txtModo , 9)==false){return false;}		    //会計後一括取消金額
        if (afNumCheck(document.frmMeisai.txtTeiken , 6)==false){return false;}		    //POSﾒﾆｭｰ取消件数
        if (afNumCheck(document.frmMeisai.txtTei , 9)==false){return false;}		    //POSﾒﾆｭｰ取消金額
        if (afNumCheck(document.frmMeisai.txtJyunbi , 9)==false){return false;}		    //準備金
        if (afNumCheck(document.frmMeisai.txtNyuken , 6)==false){return false;}		    //入金件数
        if (afNumCheck(document.frmMeisai.txtNyu , 9)==false){return false;}		    //入金金額
        if (afNumCheck(document.frmMeisai.txtSyuken , 6)==false){return false;}		    //出金件数
        if (afNumCheck(document.frmMeisai.txtSyu , 9)==false){return false;}		    //出金金額
        if (afNumCheck(document.frmMeisai.txtHenken , 6)==false){return false;}		    //返金件数
        if (afNumCheck(document.frmMeisai.txtHen , 9)==false){return false;}		    //返金金額
        if (afNumCheck(document.frmMeisai.txtRejiZan , 9)==false){return false;}	    //レジ残高

        if (afNumCheck(document.frmMeisai.txtShiireJ , 9)==false){return false;}	    //仕入準備金
        if (afNumCheck(document.frmMeisai.txtShiire , 9)==false){return false;}		    //仕入金
        if (afNumCheck(document.frmMeisai.txtKuri , 9)==false){return false;}		    //繰越準備金
        if (afNumCheck(document.frmMeisai.txtTuri , 9)==false){return false;}		    //釣銭回収額
        if (afNumCheck(document.frmMeisai.txtGinnyu , 9)==false){return false;}		    //銀行入金額

        if (afNumCheck(document.frmMeisai.txt10000 , 4)==false){return false;}		    //金種10000
        if (afNumCheck(document.frmMeisai.txt5000 , 4)==false){return false;}		    //金種5000
        if (afNumCheck(document.frmMeisai.txt2000 , 4)==false){return false;}		    //金種2000
        if (afNumCheck(document.frmMeisai.txt1000 , 4)==false){return false;}		    //金種1000
        if (afNumCheck(document.frmMeisai.txt500 , 4)==false){return false;}		    //金種500
        if (afNumCheck(document.frmMeisai.txt100 , 4)==false){return false;}		    //金種100
        if (afNumCheck(document.frmMeisai.txt50 , 4)==false){return false;}			    //金種50
        if (afNumCheck(document.frmMeisai.txt10 , 4)==false){return false;}			    //金種10
        if (afNumCheck(document.frmMeisai.txt5 , 4)==false){return false;}			    //金種5
        if (afNumCheck(document.frmMeisai.txt1 , 5)==false){return false;}			    //金種1
    
        if (afNumCheck(document.frmMeisai.txtHandyken , 6)==false){return false;}	    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
        if (afNumCheck(document.frmMeisai.txtHandy , 9)==false){return false;}		    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
        if (afNumCheck(document.frmMeisai.txtBeforeKaikeiken , 6)==false){return false;}//会計前一括取消件数
        if (afNumCheck(document.frmMeisai.txtBeforeKaikei , 9)==false){return false;}	//会計前一括取消金額

        //理論残高を再計算 ⇒ レジ残金・銀行入金額の再計算
        afSetRiron();
        //金種合計を再計算 ⇒ レジ残金・銀行入金額の再計算
        afSetKinsyuGoukei();
	
        if (afNumCheck(document.frmMeisai.txtKabu , 9)==false){return false;}	                //過不足
        if (afNumCheck(document.frmMeisai.txtNyukabu , 9)==false){return false;}	            //入金後過不足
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
        afCanmaFormat(document.frmMeisai.txtJyunuri)		//純売上
        
        if (apintReducedTaxRateFlg) {
            afCanmaFormat(document.frmMeisai.txtSotoStandard)       //標準税率分(外税対象売上)
            afCanmaFormat(document.frmMeisai.txtSotoReduced)        //軽減税率分(外税対象売上)
            afCanmaFormat(document.frmMeisai.txtUchiStandard)       //標準税率分(内税対象売上)
            afCanmaFormat(document.frmMeisai.txtUchiReduced)        //軽減税率分(内税対象売上)
            afCanmaFormat(document.frmMeisai.txtSyouhiStandard)     //標準税率分(消費税)
            afCanmaFormat(document.frmMeisai.txtSyouhiReduced)      //軽減税率分(消費税)
            afCanmaFormat(document.frmMeisai.txtUchiSyouhiStandard) //標準税率分(内税消費税)
            afCanmaFormat(document.frmMeisai.txtUchiSyouhiReduced)  //軽減税率分(内税消費税)
        } else {
            afCanmaFormat(document.frmMeisai.txtSoto)		    //外税対象売上
            afCanmaFormat(document.frmMeisai.txtUchi)		    //内税対象売上
            afCanmaFormat(document.frmMeisai.txtSyouhi)		    //消費税
            afCanmaFormat(document.frmMeisai.txtUchiSyouhi)	    //内税消費税
        }

        afCanmaFormat(document.frmMeisai.txtHika)		    //非課税
        afCanmaFormat(document.frmMeisai.txtKumi)		    //組数
        afCanmaFormat(document.frmMeisai.txtKyaku)		    //客数
        afCanmaFormat(document.frmMeisai.txtGenkumi)	    //現金組数
        afCanmaFormat(document.frmMeisai.txtGen)		    //現金金額
        afCanmaFormat(document.frmMeisai.txtCrekumi)	    //クレジット組数
        afCanmaFormat(document.frmMeisai.txtCre)		    //クレジット金額
        afCanmaFormat(document.frmMeisai.txtKinkumi)	    //金券組数
        afCanmaFormat(document.frmMeisai.txtKin)		    //金券金額
        afCanmaFormat(document.frmMeisai.txtCTAkumi)	    //クーポン釣銭有り組数
        afCanmaFormat(document.frmMeisai.txtCTA)		    //クーポン釣銭有り金額
        afCanmaFormat(document.frmMeisai.txtCTNkumi)	    //クーポン釣銭無し組数
        afCanmaFormat(document.frmMeisai.txtCTN)		    //クーポン釣銭無し金額
        afCanmaFormat(document.frmMeisai.txtKakekumi)	    //掛売組数
        afCanmaFormat(document.frmMeisai.txtKake)		    //掛売金額
        afCanmaFormat(document.frmMeisai.txtHasukumi)	    //端数値引組数
        afCanmaFormat(document.frmMeisai.txtHasu)		    //端数値引金額
        afCanmaFormat(document.frmMeisai.txtModoken)	    //会計後一括取消件数
        afCanmaFormat(document.frmMeisai.txtModo)		    //会計後一括取消金額
        afCanmaFormat(document.frmMeisai.txtTeiken)		    //POSﾒﾆｭｰ取消件数
        afCanmaFormat(document.frmMeisai.txtTei)		    //POSﾒﾆｭｰ取消金額
        afCanmaFormat(document.frmMeisai.txtJyunbi)		    //準備金
        afCanmaFormat(document.frmMeisai.txtNyuken)		    //入金件数
        afCanmaFormat(document.frmMeisai.txtNyu)		    //入金金額
        afCanmaFormat(document.frmMeisai.txtSyuken)		    //出金件数
        afCanmaFormat(document.frmMeisai.txtSyu)		    //出金金額
        afCanmaFormat(document.frmMeisai.txtHenken)		    //返金件数
        afCanmaFormat(document.frmMeisai.txtHen)		    //返金金額
        afCanmaFormat(document.frmMeisai.txtRejiZan)	    //レジ残高
	
        afCanmaFormat(document.frmMeisai.txtShiireJ)	    //仕入準備金
        afCanmaFormat(document.frmMeisai.txtShiire)		    //仕入金
        afCanmaFormat(document.frmMeisai.txtKuri)		    //繰越準備金
        afCanmaFormat(document.frmMeisai.txtTuri)		    //釣銭回収額
        afCanmaFormat(document.frmMeisai.txtGinnyu)		    //銀行入金額

        afCanmaFormat(document.frmMeisai.txt10000)		    //金種10000
        afCanmaFormat(document.frmMeisai.txt5000)		    //金種5000
        afCanmaFormat(document.frmMeisai.txt2000)		    //金種2000
        afCanmaFormat(document.frmMeisai.txt1000)		    //金種1000
        afCanmaFormat(document.frmMeisai.txt500)		    //金種500
        afCanmaFormat(document.frmMeisai.txt100)		    //金種100
        afCanmaFormat(document.frmMeisai.txt50)			    //金種50
        afCanmaFormat(document.frmMeisai.txt10)			    //金種10
        afCanmaFormat(document.frmMeisai.txt5)			    //金種5
        afCanmaFormat(document.frmMeisai.txt1)			    //金種1
	
        afCanmaFormat(document.frmMeisai.txtHandyken)	    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
        afCanmaFormat(document.frmMeisai.txtHandy)		    //ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
        afCanmaFormat(document.frmMeisai.txtBeforeKaikeiken)//会計前一括取消件数
        afCanmaFormat(document.frmMeisai.txtBeforeKaikei)	//会計前一括取消金額
        afCanmaFormat(document.frmMeisai.txtKabu)	        //過不足
        afCanmaFormat(document.frmMeisai.txtNyukabu)	    //入金後過不足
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
        if (afPluschk(document.frmMeisai.txtJyunuri)==false){return false;}		    //純売上
        
        if (afPluschk(document.frmMeisai.hidSoto)==false){return false;}		    //外税対象売上
        if (afPluschk(document.frmMeisai.hidSotoStandard)==false){return false;}    //標準税率分(外税対象売上)
        if (afPluschk(document.frmMeisai.hidSotoReduced)==false){return false;}     //軽減税率分(外税対象売上)
        if (afPluschk(document.frmMeisai.hidUchi)==false){return false;}		    //内税対象売上
        if (afPluschk(document.frmMeisai.hidUchiStandard)==false){return false;}    //標準税率分(内税対象売上)
        if (afPluschk(document.frmMeisai.hidUchiReduced)==false){return false;}     //軽減税率分(内税対象売上)
        if (afPluschk(document.frmMeisai.txtHika)==false){return false;}		    //非課税対象売上
        if (afPluschk(document.frmMeisai.hidSyouhi)==false){return false;}		    //消費税
        if (afPluschk(document.frmMeisai.hidSyouhiStandard)==false){return false;}  //標準税率分(消費税)
        if (afPluschk(document.frmMeisai.hidSyouhiReduced)==false){return false;}   //軽減税率分(消費税)
        if (afPluschk(document.frmMeisai.hidUchiSyouhi)==false){return false;}		//内税消費税
        if (afPluschk(document.frmMeisai.hidUchiSyouhiStandard)==false){return false;}  //標準税率分(内税消費税)
        if (afPluschk(document.frmMeisai.hidUchiSyouhiReduced)==false){return false;}   //軽減税率分(内税消費税)
        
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
        if (afPluschk(document.frmMeisai.txtNyukabu)==false){return false;}		    //入金後過不足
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
        if (afPluschk(document.frmMeisai.txtHansokuTaishoUriage)==false){return false;}	    //販促対象売上
        if (afPluschk(document.frmMeisai.txtTatekaeKin)==false){return false;}		        //立替金
        if (afPluschk(document.frmMeisai.txtRyoshushoHakkouKingaku)==false){return false;}	//領収証発行金額

        return true;
    }
    
    //更新用hidden項目ｾｯﾄ処理
    function asSetHiddenBeforeUpdate() {
        
        var valSoto;                //外税対象売上
        var valSotoStandard;        // 標準税率分
        var valSotoReduced;         // 軽減税率分
        var valUchi;                //内税対象売上
        var valUchiStandard;        // 標準税率分
        var valUchiReduced;         // 軽減税率分
        var valSyouhi;              //消費税
        var valSyouhiStandard;      // 標準税率分
        var valSyouhiReduced;       // 軽減税率分
        var valUchiSyouhi;          //内税消費税
        var valUchiSyouhiStandard;  // 標準税率分
        var valUchiSyouhiReduced;   // 軽減税率分

        if (apintReducedTaxRateFlg) {
            //軽減税率開始日以降
            // ｾｯﾄする値の取得
            valSoto               = lblSumSoto.innerHTML;
            valSotoStandard       = $('input[name="txtSotoStandard"]').val();
            valSotoReduced        = $('input[name="txtSotoReduced"]').val();
            valUchi               = lblSumUchi.innerHTML;
            valUchiStandard       = $('input[name="txtUchiStandard"]').val();
            valUchiReduced        = $('input[name="txtUchiReduced"]').val();
            valSyouhi             = lblSumSyouhi.innerHTML;
            valSyouhiStandard     = $('input[name="txtSyouhiStandard"]').val();
            valSyouhiReduced      = $('input[name="txtSyouhiReduced"]').val();
            valUchiSyouhi         = lblSumUchiSyouhi.innerHTML;
            valUchiSyouhiStandard = $('input[name="txtUchiSyouhiStandard"]').val();
            valUchiSyouhiReduced  = $('input[name="txtUchiSyouhiReduced"]').val();

            // hidden項目に値をｾｯﾄ
            $('input[name="hidSoto"]').val(valSoto);
            $('input[name="hidSotoStandard"]').val(valSotoStandard);
            $('input[name="hidSotoReduced"]').val(valSotoReduced);
            $('input[name="hidUchi"]').val(valUchi);
            $('input[name="hidUchiStandard"]').val(valUchiStandard);
            $('input[name="hidUchiReduced"]').val(valUchiReduced);
            $('input[name="hidSyouhi"]').val(valSyouhi);
            $('input[name="hidSyouhiStandard"]').val(valSyouhiStandard);
            $('input[name="hidSyouhiReduced"]').val(valSyouhiReduced);
            $('input[name="hidUchiSyouhi"]').val(valUchiSyouhi);
            $('input[name="hidUchiSyouhiStandard"]').val(valUchiSyouhiStandard);
            $('input[name="hidUchiSyouhiReduced"]').val(valUchiSyouhiReduced);
        } else {
            //軽減税率開始日前
            // ｾｯﾄする値の取得
            valSoto = $('input[name="txtSoto"]').val();
            valUchi = $('input[name="txtUchi"]').val();
            valSyouhi = $('input[name="txtSyouhi"]').val();
            valUchiSyouhi = $('input[name="txtUchiSyouhi"]').val();

            // hidden項目に値をｾｯﾄ
            $('input[name="hidSoto"]').val(valSoto);
            $('input[name="hidUchi"]').val(valUchi);
            $('input[name="hidSyouhi"]').val(valSyouhi);
            $('input[name="hidUchiSyouhi"]').val(valUchiSyouhi);
        }
        
        return true;
    }
    
    //Enter押下でフォーカス移動
    function afEnterToTab(vObject){
        var xNextTabIndex = vObject.tabIndex + 1;
        $("[tabindex=" + xNextTabIndex + "]").focus().select();
    }
    //-->
</script>
<%
End Sub
%>