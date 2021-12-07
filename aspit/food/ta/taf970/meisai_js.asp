<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細部用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForMeisai() 
'*  機能概要    : 検索部用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'************************************************************************
Call cfChgNumToStr     'カンマ編集処理
Call cfChgStrToNum     'カンマ削除
Call cfFmtPoint        '小数点フォーマット
Call csRoundNumber     '四捨五入
%>

<script Language="JavaScript">
<!--

<% Call csFuncToHankaku %>
<% Call csFuncIsBlank %>
<% Call csFuncIsNumeric2 %>

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apInputNumber;
<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function () {

    if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
        if (!(document.frmMeisai && document.frmMeisai.txtRatio7 && document.frmMeisai.txtYosokuKg)) {
            return;
        }
       
        <%'数値入力用オブジェクト取得'%>
        apInputNumber = new InputNumber(); 
        apInputNumber.clearInput(); 

        var xKey;
        
        <%'曜日別達成率'%>
        for (var xIdx = 1; xIdx <= 7; xIdx++) {
            var xYoubi;
            switch (xIdx){
                case 1: xYoubi = "日";   break;
                case 2: xYoubi = "月";   break;
                case 3: xYoubi = "火";   break;
                case 4: xYoubi = "水";   break;
                case 5: xYoubi = "木";   break;
                case 6: xYoubi = "金";   break;
                case 7: xYoubi = "土";   break;
            }
            
            xKey = "Ratio" + xIdx;
            apInputNumber.addInput("lbl" + xKey, {"fieldId": "idTxt" + xKey, "intlength":3, "declength":1, "AllowNegative":false, "name":"曜日別達成率：" + xYoubi +"曜日", "top":100});
        }

        var xRowNum = frmMeisai.hidRowNum.value;
        <%'当年予測金額' %>
        for (var xIdx = 1; xIdx <= xRowNum; xIdx++) {
        
            var xMmDdDate = $("#idFullDate" + xIdx).val().slice(5);

            <%'レイヤ垂直位置を日付毎に調整'%>
            var xTop = xIdx * 27 + 300

            xKey = "YosokuKg" + xIdx;
            apInputNumber.addInput("lbl" + xKey, {"fieldId": "idTxt" + xKey, "intlength":9, "declength":0, "AllowNegative":false, "validate":afFuncValidate(xIdx), "name":"当年予測金額:" + xMmDdDate, "top":xTop});
        }
    }
})

<%'
'************************************************************************
'*  JS関数名    : afFuncValidate
'*  機能概要    : 数値入力レイヤの閉じる前に呼び出される関数の取得処理
'*  引数        : vIdx : 識別用のキー
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 新規作成 by 川村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11 by 吉村
'************************************************************************
%>
function afFuncValidate(vIdx) {
    return function() {
        // フォーカスロスト時の動作をさせる
        asjTxtYosokuKgOnBlur(vIdx - 1);

        //カンマ除去 → カンマ区切り
        var jLblYosokuKgObj = $("#lblYosokuKg" + vIdx);
        var xNumber = cfChgStrToNum(jLblYosokuKgObj.text());
        jLblYosokuKgObj.text(cfChgNumToStr(xNumber));

        return true;
    }
}

// ==========================================
// 機能概要: Enterキー押下時処理(PCのみ)
// ==========================================
$(document).bind("keydown",
  function (e) {
      if(cfEqDeviceType(G_CON_DEVICE_PC)) {
          if(cfIsKeyPressEnter(event)) {
			  //当年予算金額でEnterが押された場合
			  if ((event.srcElement.id).indexOf("idTxtYosokuKg") != -1) {
				  var xIdx = (event.srcElement.id).slice(13);

				  //最後の行かどうか？
				  xIdx = Number(xIdx) + 1;
				  if (document.getElementById("idTxtYosokuKg" + xIdx) == undefined) {
					  //1行目へフォーカス移動
					  frmMeisai.idTxtYosokuKg1.focus();
				  } else {
				      // 次の行へフォーカス移動
				      document.getElementById("idTxtYosokuKg" + xIdx).focus();
				  }
			  }
  	  	  }
  	  }
  });

// ==========================================
// 機能概要: 反映ボタン押下時処理
// ==========================================
function asjBtnReflectionOnClick(vIdx)
{
	// 予測金額チェックエラーがない場合のみ実施
	if(document.frmKensaku.hidInputChkFlg.value == 0) {
		// 入力チェック
	    var jObj = document.frmMeisai["txtRatio" + vIdx.toString()];

	    if(!csFuncIsBlank(jObj, '曜日別達成率')){ return false; }
	    if(!csFuncIsNumeric2(jObj,3,1)){ return false; }
		
	    // マイナス値チェック
		if (jObj.value < 0) {
		    alert(MSG_ERR003_1);
		    jObj.select();
		    jObj.focus();
		    return false;
		}
		
		if (!confirm('「当年予算金額×曜日別達成率」に反映しますが、よろしいですか？')) {
			return false;
		}

		// 予算×曜日別達成率反映処理
		asjReflectTasseiKingaku(vIdx);
	
		// 予算×曜日達成率合計再計算処理
		asjReCalcSumTasseiKingaku();
	}
}

// ==========================================
// 機能概要: 予算×曜日別達成率反映処理
// ==========================================
function asjReflectTasseiKingaku(vYoubiIdx)
{
	var jRowNum = frmMeisai.hidRowNum.value;
	var jRate = $("#idTxtRatio" + vYoubiIdx).val() / 100;
	var jVal = 0;
	var jYosanKg;
	var jWeekDayCdObj;
	var jYosanKgObj;
	var jTasseiKgObj;

	// 該当曜日の金額を再計算する
	for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
		if (jRowNum == 1) {
			// 範囲指定が1日の場合のObject名設定
		    jWeekDayCdObj = frmMeisai.hidBunsekiWeekDayCd;
			jYosanKgObj = idYosanKg;
			jTasseiKgObj = idTasseiKg;
		} else {
			// 範囲指定が複数日の場合のObject名設定
		    jWeekDayCdObj = frmMeisai.hidBunsekiWeekDayCd[jIdx];
			jYosanKgObj = idYosanKg[jIdx];
			jTasseiKgObj = idTasseiKg[jIdx];
		}

		// 反映対象の曜日と等しい曜日の場合だけ、値を再計算する
        if (jWeekDayCdObj.value == vYoubiIdx) {
			jYosanKg = cfChgStrToNum(asjTrimStr(jYosanKgObj.innerText));
			jVal = csRoundNumber(Number(jYosanKg) * Number(jRate), 1, 1);
			
			// 値のセット
			jTasseiKgObj.innerText = cfChgNumToStr(Number(jVal),1); + " ";
        }
    }
}

// ==========================================
// 機能概要: 予算×曜日達成率合計再計算処理
// ==========================================
function asjReCalcSumTasseiKingaku()
{
    var jRowNum = frmMeisai.hidRowNum.value;
    var jSumVal = 0;
    var jTasseiKgObj;

    for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
        
        if (jRowNum == 1) {
			// 範囲指定が1日の場合のObject名設定
			jTasseiKgObj = idTasseiKg;
		} else {
			// 範囲指定が複数日の場合のObject名設定
			jTasseiKgObj = idTasseiKg[jIdx];
		}
        
        jSumVal = jSumVal + cfChgStrToNum(asjTrimStr(jTasseiKgObj.innerText));
    }
    
    // 当年予測金額合計に値をセット
    idSumTassei.innerText= cfChgNumToStr(Number(jSumVal),1) + " ";
}

// ==========================================
// 機能概要: 予算×曜日別達成率リンク押下時処理
// ==========================================
function asjTasseiLinkOnClick(vIdx)
{
    // 当年予算金額×曜日別達成率の桁数チェック
    if (!asjChkInputTasseiKg(vIdx)) {
        return false;
    }

	// 予測金額チェックエラーがない場合のみ実施
	if(document.frmKensaku.hidInputChkFlg.value == 0) {
		if (!confirm('「当年予算金額×曜日別達成率」を「当年予測金額」に複写してよろしいですか？')) {
			return false;
		}
	
		// 予算×達成率金額複写処理
		asjCopyTasseiKingaku(vIdx);
	}
}

// ==========================================
// 機能概要: 予算×達成率金額複写処理
// ==========================================
function asjCopyTasseiKingaku(vIdx)
{
    var jRowNum = frmMeisai.hidRowNum.value;
    var jTasseiKgTxt;
    var jYosokuKgObj;

    // Object名設定
    if (jRowNum == 1) {
        jTasseiKgTxt = asjTrimStr(idTasseiKg.innerText);
        jYosokuKgObj = frmMeisai.txtYosokuKg;
    } else {
        jTasseiKgTxt = asjTrimStr(idTasseiKg[vIdx].innerText);
        jYosokuKgObj = frmMeisai.txtYosokuKg[vIdx];
    }

    // 該当の当年予測金額テキストに値を複写
    if(!cfEqDeviceType(G_CON_DEVICE_PC)){
        // textを変更
        $("#lblYosokuKg" + (Number(vIdx) + 1)).text(jTasseiKgTxt);
    }
    //value値を変更
    jYosokuKgObj.value = jTasseiKgTxt;
    
    // 当年予測金額合計・構成比再計算処理
    asjReCalcSumYosokuAndKouseiHi();
    
}

// ==========================================
// 機能概要: 当年予測金額合計の再計算処理
// ==========================================
function asjReCalcSumYosokuAndKouseiHi()
{
    var jRowNum = frmMeisai.hidRowNum.value;
    var jSumVal = 0;
    var jYosokuKgObj;

    for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
        
        // Object名設定
        if (jRowNum == 1) {
			jYosokuKgObj = frmMeisai.txtYosokuKg;
        } else {
			jYosokuKgObj = frmMeisai.txtYosokuKg[jIdx];
        }
        
        jSumVal = jSumVal + cfChgStrToNum(jYosokuKgObj.value);
    }
    
    // 当年予測金額合計に値をセット
    idSumYosoku.innerText= cfChgNumToStr(Number(jSumVal),1);
    
    // 予測金額合計変更時は、構成比も再計算する
    for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
        asjReCalcKouseiHi(jIdx);
    }
}

// ==========================================
// 機能概要: 構成比の再計算処理
// ==========================================
function asjReCalcKouseiHi(vIdx)
{
    var jSumVal = cfChgStrToNum(idSumYosoku.innerText);
    var jSetVal = 0;
    var jYosoku;
    var jKouseihiObj;
    var jRowNum = frmMeisai.hidRowNum.value;
    
    // 構成比計算対象の予測金額の設定
    if (jRowNum == 1) {
		jYosoku = cfChgStrToNum(frmMeisai.txtYosokuKg.value);
		jKouseihiObj = idKoseihi;
    } else {
		jYosoku = cfChgStrToNum(frmMeisai.txtYosokuKg[vIdx].value);
		jKouseihiObj = idKoseihi[vIdx];
    }

    if (jSumVal != 0 && jYosoku != 0) {
		jSetVal = csRoundNumber((jYosoku / jSumVal) * 1000, 1, 1);
		jSetVal = jSetVal / 10;
    }

    // 構成比の該当箇所に値をセット
    jKouseihiObj.innerText= cfFmtPoint(String(jSetVal), 1) + ' %';
}

// ==========================================
// 機能概要: 予算×曜日別達成率の複写ボタン押下時処理
// ==========================================
function asjCopyMeisaiItem() 
{
    // 当年予算金額×曜日別達成率の桁数チェック
    if (!asjChkInputTasseiKg()) {
        return false;
    }

	// 予測金額チェックエラーがない場合のみ実施
	if(document.frmKensaku.hidInputChkFlg.value == 0) {
		if (!confirm('全ての「当年予算金額×曜日別達成率」を「当年予測金額」に複写してよろしいですか？')) {
			return false;
		}

		// 項目の複写
		var jRowNum = frmMeisai.hidRowNum.value;
		var jTasseiKgTxt;
		var jYosokuKgObj;

		for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
		    // Object名設定
			if (jRowNum == 1) {
			    jTasseiKgTxt = asjTrimStr(idTasseiKg.innerText);
			    jYosokuKgObj = frmMeisai.txtYosokuKg;
			} else {
			    jTasseiKgTxt = asjTrimStr(idTasseiKg[jIdx].innerText);
			    jYosokuKgObj = frmMeisai.txtYosokuKg[jIdx];
			}

		    // 当年予測金額テキストに値を複写
			if(!cfEqDeviceType(G_CON_DEVICE_PC)){
                //textを変更
			    $("#lblYosokuKg" + (jIdx + 1)).text(jTasseiKgTxt);
			}
            //value値を変更
			jYosokuKgObj.value = jTasseiKgTxt;
		}
		// 当年予測金額合計・構成比再計算処理
		asjReCalcSumYosokuAndKouseiHi();
	}
}

// ==========================================
// 機能概要: 当年予算金額×曜日別達成率の桁数チェック(9桁以下、チェックOK)
// ==========================================
function asjChkInputTasseiKg(vIdx)
{
    var jRowNum = frmMeisai.hidRowNum.value;
    var jTasseiKgObj;

    if(vIdx){
        // リンク押下時
        if (jRowNum == 1) {
            jTasseiKgObj = idTasseiKg;
        } else {
            jTasseiKgObj = idTasseiKg[vIdx];
        }

    }else{
        // 複写ボタン押下時
        for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
            // Object名設定
            if (jRowNum == 1) {
                jTasseiKgObj = idTasseiKg;
            } else {
                jTasseiKgObj = idTasseiKg[jIdx];
            }
            //999999999以上が入力された場合
            if (cfChgStrToNum(asjTrimStr(jTasseiKgObj.innerText)) > 999999999){
                break;
            }
        }
    }

    //999999999以上が入力された場合
    if (cfChgStrToNum(asjTrimStr(jTasseiKgObj.innerText)) > 999999999){
        // 当年予算金額に9桁以上の入力はできません。
        alert('当年予測金額に\n' + cfReplaceMessage(MSG_ERR005,"9"));
        return false;
    }

    return true;
}

// ==========================================
// 機能概要: 予測金額テキストからフォーカスロスト時の処理
// ==========================================
function asjTxtYosokuKgOnBlur(vIdx)
{
	var jVal;
	var jYosokuKgObj;
	var jRowNum = frmMeisai.hidRowNum.value;
	if (jRowNum == 1) {
		jYosokuKgObj = frmMeisai.txtYosokuKg;
	} else {
		jYosokuKgObj = frmMeisai.txtYosokuKg[vIdx];
	}

	// 入力チェック
	if (!asjChkInputYosokuKg(vIdx)) {
		jYosokuKgObj.value = 0;
		jYosokuKgObj.select();
		return false;
	}
	
	
	// 入力値カンマ編集
	jVal = asjTrimStr(jYosokuKgObj.value);
	jYosokuKgObj.value = cfChgNumToStr(Number(cfChgStrToNum(jVal)), 1);

	// 当年予測金額合計・構成比再計算処理
	asjReCalcSumYosokuAndKouseiHi();    
}

// ==========================================
// 機能概要: 予測金額テキスト入力チェック
// ==========================================
function asjChkInputYosokuKg(vIdx)
{
    var jObj;
	var jWkData;
	var jRowNum = frmMeisai.hidRowNum.value;
	
	// Object名設定
	if (jRowNum == 1) {
	    jObj = document.frmMeisai.txtYosokuKg;   
	} else {
		jObj = document.frmMeisai.txtYosokuKg[vIdx];
	}

	if (jObj.value == "") {
		// 値が未入力の場合、0をセット(チェックOK)
		jObj.value = 0;
		document.frmKensaku.hidInputChkFlg.value = 0;
		return true;
	}

	// 入力値チェック
	if (jObj.value != 0 ){
		// 入力値の退避
		jWkData = jObj.value;
		
		// 全角 ⇒ 半角変換、カンマ除去
		csFuncToHankaku(jObj);
		jObj.value = jObj.value.split(",").join("");
		
		//999999999以上が入力された場合
  	    if (asjTrimStr(jObj.value) > 999999999){
  			//エラーメッセージ
  			alert(cfReplaceMessage(MSG_ERR005,"9"));
  			
  			// 入力値を戻す、エラーフラグ設定
			jObj.value = jWkData;
			document.frmKensaku.hidInputChkFlg.value = 1;
  	    
			//Androidタブレット判定(無限ループ対策)
  			<% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  				jObj.focus();
  			<% Else %> 	    
  				setTimeout(function(){jObj.focus();}, 200);
  			<% End If %>
  	    
  			return false;
  		}

		// マイナス値チェック
		if (asjTrimStr(jObj.value) < 0) {
			// エラーメッセージ
			alert(MSG_ERR003_1);
			
			// 入力値を戻す、エラーフラグ設定
			jObj.value = jWkData;
			document.frmKensaku.hidInputChkFlg.value = 1;

			//Androidタブレット判定(無限ループ対策)
  			<% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  			       jObj.focus();
  			<% Else %> 	    
  				   setTimeout(function(){jObj.focus();}, 200);
  			<% End If %>
			return false;
		}
		
		// 数値・桁数チェック
		if (!asjIsNumeric(jObj, 9, 0)){
			// 入力値を戻す、エラーフラグ設定
			jObj.value = jWkData;
			document.frmKensaku.hidInputChkFlg.value = 1;
			
			//Androidタブレット判定(無限ループ対策)
  			<% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  			       jObj.focus();
  			<% Else %> 	    
  				   setTimeout(function(){jObj.focus();}, 200);
  			<% End If %>
			return false;
		}
	}
	
	// チェックOK
	document.frmKensaku.hidInputChkFlg.value = 0;	
	return true;
}

// ==========================================
// 機能概要: 入力チェック(数値以外不可)
//    ※エラー箇所へのonFocus時、Androidタブレットで
//      無限ループとなってしまうのを回避するため通関数の代替版を使用。
// ==========================================
function asjIsNumeric(txtBox, vNumSeisu, vNumSyosu)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;

	// 半角全角スペースを削除
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	
	// 先頭に符号があるなら一時退避させる
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	
	// 先頭が"0"なら取り除く
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	
	// 先頭が"."なら0を先頭に加える
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	
	// 最後が"."なら"."を取り除く
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			return false;
		}
	}

	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length > vNumSeisu){
		alert("規定以上の数値を入力しています");
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu > vNumSyosu){
		if (vNumSyosu==0){
			alert("小数は入力できません");
		}else{
			alert("小数部分は" + vNumSyosu + "桁以内です");}
		return false;
	}
	
	return true;
}

// ==========================================
// 機能概要: リセットボタン押下時処理
// ==========================================
function asjMeisaiReset()
{
 
    // 予測金額チェックエラーがない場合のみ実施
    if(document.frmKensaku.hidInputChkFlg.value == 0) {
        
        //フォームリセット
        frmMeisai.reset();

        //ソフトウェアキーボード搭載用の初期化 
        if(!cfEqDeviceType(G_CON_DEVICE_PC)){
            
            var jHidValue;      //リセット用データ
            //曜日別達成率
            for(var jIdx = 1; jIdx <= 7; jIdx++){
                jHidValue = $("#idHidRatio" + jIdx).val();
                // textとvalue値に初期値をセット
                $("#lblRatio" + jIdx).text(jHidValue);
                $("#idTxtRatio" + jIdx).val(jHidValue);
            }

            //当年予測金額
            var jRowNum = frmMeisai.hidRowNum.value;
            for (var jIdx = 1; jIdx <= jRowNum; jIdx++) {
                jHidValue = $("#idHidYosokuKg" + jIdx).val();
                // textとvalue値に初期値をセット
                $("#lblYosokuKg" + jIdx).text(jHidValue);
                $("#idTxtYosokuKg" + jIdx).val(jHidValue);
            }
        }

	    // 当年予測金額合計再計算処理
        asjReCalcSumYosokuAndKouseiHi();

        // 予算×曜日別達成率リセット処理(リセット後の達成率×予算)
	    for (var jYoubiIdx = 1; jYoubiIdx <= 7; jYoubiIdx++) {
		    // 日～月までの達成率掛ける予算を再計算
		    asjReflectTasseiKingaku(jYoubiIdx);
	    }

	    // 予算×曜日達成率合計再計算処理
	    asjReCalcSumTasseiKingaku();
	}
}

// ==========================================
// 機能概要: 更新処理実行
// ==========================================
function asjBtnUpdateOnClick()
{
    // 予測金額チェックエラーがない場合のみ実施
    if(document.frmKensaku.hidInputChkFlg.value == 0) {
        // 入力値ALL0チェック(ALL0の場合はメッセージ表示)
        if (!asjChkInputAll0()) {
            // 「有効な数値がありませんが登録してもよろしいですか？」
            if (!confirm('対象期間の予測金額に有効な数値がありません。登録してもよろしいですか？')) {
                return false;
            }
        } else {
            // 「更新してもよろしいですか？」
            if (!confirm(MSG_COMF003)) {
                return false;
            }
        }
	
		// 登録処理実行の場合、入力値のカンマ編集を外す
		var jRowNum = frmMeisai.hidRowNum.value;
	
		for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
			if (jRowNum == 1) {
				frmMeisai.txtYosokuKg.value = cfChgStrToNum(frmMeisai.txtYosokuKg.value);
			} else {
				frmMeisai.txtYosokuKg[jIdx].value = cfChgStrToNum(frmMeisai.txtYosokuKg[jIdx].value);
			}
		}
	
		// Phase設定・submit処理
		asjAllCommandButtonDispChange(0);
		frmMeisai.hidPhase.value = '<%=P_CON_UPDATE%>';
		frmMeisai.submit();
	}
}

// ==========================================
// 機能概要: 入力値ALL0チェック(ALL0でない場合、チェックOK)
// ==========================================
function asjChkInputAll0()
{
	var jRowNum = frmMeisai.hidRowNum.value;
	var jChkFlg = false;
	var jYosokuKgObj;

	for (var jIdx = 0; jIdx < jRowNum; jIdx++) {
		// Object名設定
		if (jRowNum == 1) {
			jYosokuKgObj = frmMeisai.txtYosokuKg;
		} else {
			jYosokuKgObj = frmMeisai.txtYosokuKg[jIdx];
		}
		
		// 入力値が "0" でない場合、trueを返して即ループ終了
		if (cfChgStrToNum(jYosokuKgObj.value) != "0") {
			return true;
		}
	}
	return false;
}

// ==========================================
// 機能概要: 文字列の空白を除去する
// ==========================================
function asjTrimStr(str)
{
	return str.replace(/^\s+|\s+$/g, "");
}

-->
</script>
<%
End Sub
%>