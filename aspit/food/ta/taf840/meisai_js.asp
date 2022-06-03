<!-- Rev 11.7.13 meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : meisai_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.7.13 新規作成　by takaki
'*                : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*                : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************
%>
<script Language="JavaScript">
<!--

  <% Call csFuncIsBlank %> 
  <% Call csFuncIsNumeric2 %>
  <% Call csFuncToHankaku %>

var jKaisu;			//--- 回数値
var jBeforKaisu;	//--- 更新前回数値
var jKaisuSum;		//--- 回数合計値(入力分)
var jKingaku;		//--- 金額値
var jBeforKingaku;	//--- 更新前金額値
var jKingakuSum;	//--- 金額合計値(入力分)

// ==========================================
// 画面ロード時の初期処理
// ==========================================
$(function () {

    //数値入力用オブジェクト取得
    apInputNumber = new InputNumber();
    apInputNumber.clearInput();
    
    if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
        switch (document.frmMeisai.hidInputKbn.value - 0) {
            case 1:
                for (var xIdx = 0; document.frmMeisai.elements['txtKaisu' + xIdx].value; xIdx++) {
                    //値割引回数
                    apInputNumber.addInput("lblKaisu" + xIdx, {"fieldId": "txtKaisu" + xIdx, "intlength":7, "declength":0, "AllowNegative":false, "validate":afFuncValidateKaisu(xIdx), "name":"値割引回数" + $("#idKbnCode"+xIdx).text()});
                    //値割引金額
                    apInputNumber.addInput("lblKingaku" + xIdx, {"fieldId": "txtKingaku" + xIdx, "intlength":7, "declength":0, "AllowNegative":false, "validate":afFuncValidateKingaku(xIdx), "name":"値割引金額" + $("#idKbnCode"+xIdx).text()});
                }
                break;
            case 2:
                for (var xIdx = 0; document.frmMeisai.elements['txtKaisu' + xIdx].value; xIdx++) {
                    //支払回数
                    apInputNumber.addInput("lblKaisu" + xIdx, {"fieldId": "txtKaisu" + xIdx, "intlength":7, "declength":0, "AllowNegative":false, "validate":afFuncValidateKaisu(xIdx), "name":"支払回数" + $("#idKbnCode"+xIdx).text()});
                    //支払金額
                    apInputNumber.addInput("lblKingaku" + xIdx, {"fieldId": "txtKingaku" + xIdx, "intlength":7, "declength":0, "AllowNegative":false, "validate":afFuncValidateKingaku(xIdx), "name":"支払金額" + $("#idKbnCode"+xIdx).text()});
                }
                break;
        }
    }
})
    
// ==========================================
// 機能概要: 数値入力レイヤの閉じる前に呼び出される関数の取得処理
// ==========================================
function afFuncValidateKaisu(xIdx){
    return function(){

        var xKbn = document.frmMeisai.elements['hidKbnCode' + xIdx].value - 0;
        var xInputKbn = document.frmMeisai.rdoInputKbn.value - 0;

        afKeisanKaisu(xIdx,xKbn,xInputKbn);

        return true;
    }
}

function afFuncValidateKingaku(xIdx){
    return function(){

        var xKbn = document.frmMeisai.elements['hidKbnCode' + xIdx].value - 0;
        var xInputKbn = document.frmMeisai.rdoInputKbn.value - 0;

        afKeisanKingaku(xIdx,xKbn,xInputKbn);

        return true;
    }
}

// ==========================================
// 機能概要: 回数入力時の合計値を計算（回数）
// ==========================================
function afKeisanKaisu(jIdx, jKbn, jInputKbn){
// jIdx		 : 項目のｲﾝﾃﾞｯｸｽ
// jKbn		 : 種別区分
// jInputKbn : 入力区分

	jKaisu = document.frmMeisai.elements['txtKaisu' + jIdx];
	jBeforKaisu = cfChgStrToNum(document.frmMeisai.elements['hidKaisu' + jIdx].value);

	switch (jInputKbn){
	    case 1:         //---値割引明細
	        switch (jKbn){
	            case 0:		//--- 単品値引
	                jKaisuSum = idKaisuSum1.innerHTML;
	                break;
	            case 1:		//--- 割引
	                jKaisuSum = idKaisuSum0.innerHTML;
	                break;
	            case 2:		//--- 値引
	                jKaisuSum = idKaisuSum1.innerHTML;
	                break;
	            case 3:		//--- 販促券
	                jKaisuSum = idKaisuSum2.innerHTML;
	                break;
	        }
	        break;
	    case 2:         //---支払内訳
	        switch (jKbn){
	            case 0:		//--- 現金
	                jKaisuSum = idKaisuSum0.innerHTML;
	                break;
	            case 1:		//--- ｸﾚｼﾞｯﾄ
	                jKaisuSum = idKaisuSum1.innerHTML;
	                break;
	            case 2:		//--- 金券
	                jKaisuSum = idKaisuSum2.innerHTML;
	                break;
	            case 3:		//--- ｸｰﾎﾟﾝ釣あり
	                jKaisuSum = idKaisuSum3.innerHTML;
	                break;
	            case 4:		//--- ｸｰﾎﾟﾝ釣なし
	                jKaisuSum = idKaisuSum4.innerHTML;
	                break;
	            case 5:		//--- 掛売
	                jKaisuSum = idKaisuSum5.innerHTML;
	                break;
	            case 6:		//--- その他
	                jKaisuSum = idKaisuSum6.innerHTML;
	                break;
	        }
	        break;
	}

	//--- 入力チェック
	if (jKaisu.value == ''){jKaisu.value = 0;}
	if (csFuncToHankaku(jKaisu)==false){return false;}
	if (cfChgStrToNum(jKaisu.value) == null){return false;}
	jKaisu.value = cfChgStrToNum(jKaisu.value)

	//--- 合計値を計算
//	jKaisuSum = cfChgNumToStr(Math.floor((eval(cfChgStrToNum(jKaisuSum)) + eval(jKaisu.value) - Math.floor(eval(jBeforKaisu)))), 1);
//	jKaisuSum = cfChgNumToStr((eval(cfChgStrToNum(jKaisuSum) + eval(jKaisu.value) - eval(jBeforKaisu))), 1);
	jKaisuSum = cfChgNumToStr((parseInt(cfChgStrToNum(jKaisuSum)*100000) + parseInt(jKaisu.value*100000) - parseInt(jBeforKaisu*100000))/100000, 1);

	switch (jInputKbn){
	    case 1:         //---値割引明細
	        switch (jKbn){
	            case 0:		//--- 単品値引
	                idKaisuSum1.innerHTML = jKaisuSum;
	                break;
	            case 1:		//--- 割引
	                idKaisuSum0.innerHTML = jKaisuSum;
	                break;
	            case 2:		//--- 値引
	                idKaisuSum1.innerHTML = jKaisuSum;
	                break;
	            case 3:		//--- 販促券
	                idKaisuSum2.innerHTML = jKaisuSum;
	                break;
	        }
	        break;
	    case 2:         //---支払内訳
	        switch (jKbn){
	            case 0:		//--- 現金
	                idKaisuSum0.innerHTML = jKaisuSum;
	                break;
	            case 1:		//--- ｸﾚｼﾞｯﾄ
	                idKaisuSum1.innerHTML = jKaisuSum;
	                break;
	            case 2:		//--- 金券
	                idKaisuSum2.innerHTML = jKaisuSum;
	                break;
	            case 3:		//--- ｸｰﾎﾟﾝ釣あり
	                idKaisuSum3.innerHTML = jKaisuSum;
	                break;
	            case 4:		//--- ｸｰﾎﾟﾝ釣なし
	                idKaisuSum4.innerHTML = jKaisuSum;
	                break;
	            case 5:		//--- 掛売
	                idKaisuSum5.innerHTML = jKaisuSum;
	                break;
	            case 6:		//--- その他
	                idKaisuSum6.innerHTML = jKaisuSum;
	                break;
	        }
	        break;
	}
	
	//--- 更新前回数に回数をｾｯﾄ、回数をｶﾝﾏ編集して戻す
	document.frmMeisai.elements['hidKaisu' + jIdx].value = jKaisu.value
	if (cfEqDeviceType(G_CON_DEVICE_PC)) {
	    jKaisu.value = cfChgNumToStr(jKaisu.value, 1);
	} else {
	    $("#lblKaisu" + jIdx).text(cfNumericToCommaString(jKaisu.value));
	}
}

// ==========================================
// 機能概要: 金額入力時の合計値を計算（金額）
// ==========================================
function afKeisanKingaku(jIdx, jKbn, jInputKbn){
// jIdx		 : 項目のｲﾝﾃﾞｯｸｽ
// jKbn		 : 種別区分
// jInputKbn : 入力区分

	jKingaku = document.frmMeisai.elements['txtKingaku' + jIdx];
	jBeforKingaku = cfChgStrToNum(document.frmMeisai.elements['hidKingaku' + jIdx].value);

	switch (jInputKbn){
	    case 1:         //--- 値割引明細
	        switch (jKbn){
	            case 0:		//--- 単品値引
	                jKingakuSum = idKingakuSum1.innerHTML;
	                break;
	            case 1:		//--- 割引
	                jKingakuSum = idKingakuSum0.innerHTML;
	                break;
                case 2:		//--- 値引
                    jKingakuSum = idKingakuSum1.innerHTML;
                    break;
                case 3:		//--- 販促券
                    jKingakuSum = idKingakuSum2.innerHTML;
                    break;
	        }
	        break;
        case 2:         //--- 支払内訳
            switch (jKbn){
                case 0:		//--- 現金
                    jKingakuSum = idKingakuSum0.innerHTML;
                    break;
                case 1:		//--- ｸﾚｼﾞｯﾄ
                    jKingakuSum = idKingakuSum1.innerHTML;
                    break;
                case 2:		//--- 金券
                    jKingakuSum = idKingakuSum2.innerHTML;
                    break;
                case 3:		//--- ｸｰﾎﾟﾝ釣あり
                    jKingakuSum = idKingakuSum3.innerHTML;
                    break;
                case 4:		//--- ｸｰﾎﾟﾝ釣なし
                    jKingakuSum = idKingakuSum4.innerHTML;
                    break;
                case 5:		//--- 掛売
                    jKingakuSum = idKingakuSum5.innerHTML;
                    break;
                case 6:		//--- その他
                    jKingakuSum = idKingakuSum6.innerHTML;
                    break;
            }
            break;
	}

	//--- 入力チェック
	if (jKingaku.value == ''){jKingaku.value = 0;}
	if (csFuncToHankaku(jKingaku)==false){return false;}
	if (cfChgStrToNum(jKingaku.value) == null){return false;}
	jKingaku.value = cfChgStrToNum(jKingaku.value);

	//--- 合計値を計算
//	jKingakuSum = cfChgNumToStr(Math.floor((eval(cfChgStrToNum(jKingakuSum)) + eval(jKingaku.value) - Math.floor(eval(jBeforKingaku)))), 1);
//	jKingakuSum = cfChgNumToStr(eval(cfChgStrToNum(jKingakuSum)) + eval(jKingaku.value) - eval(jBeforKingaku), 1);
	jKingakuSum = cfChgNumToStr((parseInt(cfChgStrToNum(jKingakuSum)*1000000000) + parseInt(jKingaku.value*1000000000) - parseInt(jBeforKingaku*1000000000))/1000000000, 1);

	switch (jInputKbn){
	    case 1:         //--- 値割引明細
	        switch (jKbn){
	            case 0:		//--- 単品値引
	                idKingakuSum1.innerHTML = jKingakuSum;
	                break;
	            case 1:		//--- 割引
	                idKingakuSum0.innerHTML = jKingakuSum;
	                break;
	            case 2:		//--- 値引
	                idKingakuSum1.innerHTML = jKingakuSum;
	                break;
	            case 3:		//--- 販促券
	                idKingakuSum2.innerHTML = jKingakuSum;
	                break;
	        }
	        break;
	    case 2:         //--- 支払内訳
	        switch (jKbn){
	            case 0:		//--- 現金
	                idKingakuSum0.innerHTML = jKingakuSum;
	                break;
	            case 1:		//--- ｸﾚｼﾞｯﾄ
	                idKingakuSum1.innerHTML = jKingakuSum;
	                break;
	            case 2:		//--- 金券
	                idKingakuSum2.innerHTML = jKingakuSum;
	                break;
	            case 3:		//--- ｸｰﾎﾟﾝ釣あり
	                idKingakuSum3.innerHTML = jKingakuSum;
	                break;
	            case 4:		//--- ｸｰﾎﾟﾝ釣なし
	                idKingakuSum4.innerHTML = jKingakuSum;
	                break;
	            case 5:		//--- 掛売
	                idKingakuSum5.innerHTML = jKingakuSum;
	                break;
	            case 6:		//--- その他
	                idKingakuSum6.innerHTML = jKingakuSum;
	                break;
	        }
	        break;
	}
	
	//--- 更新前回数に回数をｾｯﾄ、回数をｶﾝﾏ編集して戻す
	document.frmMeisai.elements['hidKingaku' + jIdx].value = jKingaku.value
	if (cfEqDeviceType(G_CON_DEVICE_PC)) {
	    jKingaku.value = cfChgNumToStr(jKingaku.value, 1);
	} else {
	    $("#lblKingaku" + jIdx).text(cfNumericToCommaString(jKingaku.value));
	}
}

// ==========================================
// 機能概要: 更新ボタン押下時の処理
// ==========================================
//--- 更新処理
function asUpdateClick(){

	//入力ﾁｪｯｸ
	if (afInputChk()==true){
		if(confirm(MSG_COMF003)){

			//hidden項目の設定
			frmMeisai.hidShoriMode.value	= 2;	//--- 処理ﾓｰﾄﾞ(更新)
			frmMeisai.hidKensakuDisp.value = '0';	//--- 出力条件の表示制御
			frmMeisai.hidKensakuOn.value	= 1;	//--- 自画面処理内のためﾌﾗｸﾞを設定	

			//submit処理
			frmMeisai.submit();
		
			//検索ﾎﾞﾀﾝ非表示
			$("#imgKensaku").toggle(false);
			//更新ﾎﾞﾀﾝ非表示
			$("#imgUpdate").toggle(false);
		}

//	}else{
//
//		//全ての項目をｶﾝﾏ編集に再ｾｯﾄ
//		asAllCanmaFormat();
	}
}

//--- 入力ﾁｪｯｸ処理
function afInputChk(){

	var jInputKbn = document.frmMeisai.hidInputKbn.value;	//--- 入力区分(1:値割引、2:支払)
	var jCount	  = document.frmMeisai.hidMeisaiCnt.value;	//--- 明細件数
	var jCount2	  = 0;										//--- 種別件数
	var jIdx	  = 0;
	var jKaisu;
	var jKingaku;
	
	//--- 明細項目のﾁｪｯｸ
	while(jIdx < eval(jCount)+1){

		jKaisu	 = document.frmMeisai.elements['txtKaisu'	+ jIdx];
		jKingaku = document.frmMeisai.elements['txtKingaku' + jIdx];

		if (afNumCheck(jKaisu, 6)==false){return false;}
		jKaisu.value   = cfChgNumToStr(jKaisu.value, 1)
		
		if (afNumCheck(jKingaku, 9)==false){return false;}
		jKingaku.value = cfChgNumToStr(jKingaku.value, 1)

		jIdx++
	}
	
	//--- 合計項目のﾁｪｯｸ
	if (jInputKbn == 1){
		jCount2 = <%= P_CON_SHUBETU_NW %>;
	}else if (jInputKbn == 2){
		jCount2 = <%= P_CON_SHUBETU_S %>;
	}

	jIdx = 0;
	while(jIdx < jCount2){

		switch (jIdx){
		case 0:		//--- 割引/ｸﾚｼﾞｯﾄ
			jKaisuSum	= cfChgStrToNum(idKaisuSum0.innerHTML);
			jKingakuSum = cfChgStrToNum(idKingakuSum0.innerHTML);
			break;
		case 1:		//--- 値引/金券
			jKaisuSum	= cfChgStrToNum(idKaisuSum1.innerHTML);
			jKingakuSum = cfChgStrToNum(idKingakuSum1.innerHTML);
			break;
		case 2:		//--- 販促券/ｸｰﾎﾟﾝ釣あり
			jKaisuSum	= cfChgStrToNum(idKaisuSum2.innerHTML);
			jKingakuSum = cfChgStrToNum(idKingakuSum2.innerHTML);
			break;
		case 3:		//---  － /ｸｰﾎﾟﾝ釣なし
			jKaisuSum	= cfChgStrToNum(idKaisuSum3.innerHTML);
			jKingakuSum = cfChgStrToNum(idKingakuSum3.innerHTML);
			break;
		case 4:		//---  － /掛売
			jKaisuSum	= cfChgStrToNum(idKaisuSum4.innerHTML);
			jKingakuSum = cfChgStrToNum(idKingakuSum4.innerHTML);
			break;
		case 5:		//---  － /その他
			jKaisuSum	= cfChgStrToNum(idKaisuSum5.innerHTML);
			jKingakuSum = cfChgStrToNum(idKingakuSum5.innerHTML);
			break;
		}
		//--- 回数
		if (jKaisuSum > 999999 || jKaisuSum < -999999){
			alert("回数計が6桁以上の入力はできません");
			return false;
		}
		//--- 金額
		if (jKingakuSum > 999999999 || jKingakuSum < -999999999){
			alert("金額計が9桁以上の入力はできません");
			return false;
		}
		jIdx++
	}
	return true;
}
//--- 更新時入力ﾁｪｯｸ処理用関数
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
		vObject.value = cfChgNumToStr(vObject.value , 1);
		return false;
	}
	//正数ﾁｪｯｸ
	if (afPluschk(vObject)==false){
		vObject.value = cfChgNumToStr(vObject.value , 1);
		return false;
	}
	
	return true;
}
//ﾏｲﾅｽﾁｪｯｸ
function afPluschk(vObject){

	if(vObject.value < 0){
		alert("0以上を入力して下さい");
		if(vObject.disabled == false){
			vObject.focus();
		}
		return false;
	}
	return true;
}

//Enter押下でフォーカス移動
function afEnterToTab(vObject){
    var xNextTabIndex = vObject.tabIndex + 1;
    $("[tabindex=" + xNextTabIndex + "]").focus().select();
}
-->
</script>
<%
End Sub
%>