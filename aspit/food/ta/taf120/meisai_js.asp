<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.20 新規作成 by 神田
'*                : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
Sub asMeisaiJavaScript()
'************************************************************************
'*  関数名　　　: Sub asMeisaiJavaScript()
'*  機能概要　　: 明細画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%

Call csFuncToHankaku()
Call csFuncIsNumeric2()

%>

//★★★自動計算用関数★★★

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


//S組数の合計値を算出
function afSkumi(){

var jCount = document.frmMeisai.hidTimeCnt.value;
var jIdx = 0;
var jObject;
var jGoukei = 0;
var jValue;

	while (jIdx < jCount){

		jObject = document.frmMeisai.elements['txtSkumi' + jIdx]
		if (afDeleteCanma(jObject) == false){return false;}	//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
		jValue = jObject.value;
		jObject.value = cfChgNumToStr(jObject.value);	//ｶﾝﾏ編集して戻す

		jGoukei = parseInt(jGoukei*J_CNT5 + jValue*J_CNT5)/J_CNT5;

		jIdx ++
	}	
	jGoukei = cfChgNumToStr(jGoukei);
	$("#midSkumi").html(jGoukei);		//精算組数合計
	return true;
}

function afFormatCommaSkumi(xRow){
    var jObject;
    var jval;

    jObject=document.frmMeisai.elements['txtSkumi' + xRow];
    jval = jObject.value.split(",").join("");
    jObject.value = cfChgNumToStr(jval);
    afSkumi();
}

function afFormatCommaSkyaku(xRow){
    var jObject;
    var jval;
    
    jObject=document.frmMeisai.elements['txtSkyaku' + xRow];
    jval = jObject.value.split(",").join("");
    jObject.value = cfChgNumToStr(jval);
    afSkyaku(xRow)
    afSkyakuTan()
}
       
function afFormatCommaSkin(xRow){
    var jObject;
    var jval;
    
    jObject=document.frmMeisai.elements['txtSkin' + xRow];
    jval = jObject.value.split(",").join("");
    jObject.value = cfChgNumToStr(jval);
    afSkyaku(xRow)
    afSkyakuTan()
}



//S客単価の算出
function afSkyaku(vIdx){

var jKyakuValue = 0;
var jKinValue   = 0;
var jGoukei;

	jObject = document.frmMeisai.elements['txtSkyaku' + vIdx]
	if (afDeleteCanma(jObject) == false){return false;}	//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
	jKyakuValue = jObject.value;
	jObject.value  = cfChgNumToStr(jObject.value)		//ｶﾝﾏ編集して戻す

	jObject2 = document.frmMeisai.elements['txtSkin' + vIdx]
	if (afDeleteCanma(jObject2) == false){return false;}//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
	jKinValue   = jObject2.value;
	jObject2.value = cfChgNumToStr(jObject2.value)		//ｶﾝﾏ編集して戻す
	
	jGoukei = jKinValue / jKyakuValue;		//精算客単価
	jGoukei = Math.round(parseInt(jGoukei*J_CNT9)/J_CNT9)	//四捨五入
	jGoukei = cfChgNumToStr(jGoukei)		//ｶﾝﾏ編集
	if (jKyakuValue==0 || jKinValue==0){jGoukei=0}
	$("#txtStan" + vIdx).html(jGoukei);		//精算客単価

	return true;
}

//S客数・S金額・S客単価の合計を算出
function afSkyakuTan(){

var jCount = frmMeisai.hidTimeCnt.value;
var jIdx = 0;
var jObject;
var jObject2;
var jValue;
var jValue2;
var jKyaku = 0;
var jKingaku = 0;
var jTankaKei;
	
	while (jIdx < jCount){	
		
		jObject = document.frmMeisai.elements['txtSkyaku' + jIdx]
		if (afDeleteCanma(jObject) == false){return false;}	//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
		jValue = jObject.value;
		jObject.value  = cfChgNumToStr(jObject.value);		//ｶﾝﾏ編集して戻す
		
		jObject2 = document.frmMeisai.elements['txtSkin' + jIdx]
		if (afDeleteCanma(jObject2) == false){return false;}//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
		jValue2 = jObject2.value;
		jObject2.value = cfChgNumToStr(jObject2.value);		//ｶﾝﾏ編集して戻す

		jKyaku   = parseInt(jKyaku*J_CNT5 + jValue*J_CNT5)/J_CNT5;	//見出し客数
		jKingaku = parseInt(jKingaku*J_CNT9 + jValue2*J_CNT9)/J_CNT9;	//見出し金額

		jIdx ++
	}

	$("#midSkyaku").html(cfChgNumToStr(jKyaku));	//精算客数合計
	$("#midSkin").html(cfChgNumToStr(jKingaku));	//精算金額合計
	
	jTankaKei = jKingaku / jKyaku;				//精算客単価計
	jTankaKei = Math.round( parseInt(jTankaKei*J_CNT9)/J_CNT9 )	//四捨五入
	jTankaKei = cfChgNumToStr(jTankaKei);		//ｶﾝﾏ編集
	if (jKyaku==0 || jKingaku==0){jTankaKei=0}
	$("#midStan").html(jTankaKei);	//精算客単価計
	return true;
}

function afFormatCommaOkumi(xRow){
    var jObject;
    var jval;
    
    jObject=document.frmMeisai.elements['txtOkumi' + xRow];
    jval = jObject.value.split(",").join("");
    jObject.value = cfChgNumToStr(jval);
    afOkumi()
}

function afFormatCommaOkyaku(xRow){
    var jObject;
    var jval;
    
    jObject=document.frmMeisai.elements['txtOkyaku' + xRow];
    jval = jObject.value.split(",").join("");
    jObject.value = cfChgNumToStr(jval);
    afOkyaku(xRow)
    afOkyakuTan()
}

function afFormatCommaOkin(xRow){
    var jObject;
    var jval;
    
    jObject=document.frmMeisai.elements['txtOkin' + xRow];
    jval = jObject.value.split(",").join("");
    jObject.value = cfChgNumToStr(jval);
    afOkyaku(xRow)
    afOkyakuTan()
}

//O組数の合計値を算出
function afOkumi(){

var jCount = frmMeisai.hidTimeCnt.value;
var jIdx = 0;
var jObject;
var jGoukei = 0;
var jValue;

	while (jIdx < jCount){

		jObject = document.frmMeisai.elements['txtOkumi' + jIdx]
		if (afDeleteCanma(jObject) == false){return false;}	//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
		jValue = jObject.value;
		jObject.value = cfChgNumToStr(jObject.value);		//ｶﾝﾏ編集して戻す

		jGoukei = parseInt(jGoukei*J_CNT5 + jValue*J_CNT5)/J_CNT5;
		
		jIdx ++
	}

	jGoukei = cfChgNumToStr(jGoukei);
	$("#midOkumi").html(jGoukei);		//オーダー組数合計
	return true;
}

//O客単価の算出
function afOkyaku(vIdx){

var jKyakuValue = 0;
var jKinValue   = 0;
var jGoukei;

	jObject = document.frmMeisai.elements['txtOkyaku' + vIdx]
	if (afDeleteCanma(jObject) == false){return false;}	//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
	jKyakuValue    = jObject.value;
	jObject.value  = cfChgNumToStr(jObject.value)		//ｶﾝﾏ編集して戻す

	jObject2 = document.frmMeisai.elements['txtOkin' + vIdx]
	if (afDeleteCanma(jObject2) == false){return false;}//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
	jKinValue      = jObject2.value;
	jObject2.value = cfChgNumToStr(jObject2.value)		//ｶﾝﾏ編集して戻す

	jGoukei = jKinValue / jKyakuValue;		//精算客単価
	jGoukei = Math.round( parseInt(jGoukei*J_CNT9)/J_CNT9 )	//四捨五入
	jGoukei = cfChgNumToStr(jGoukei)		//ｶﾝﾏ編集
	if (jKyakuValue==0 || jKinValue==0){jGoukei=0}
	$("#txtOtan" + vIdx).html(jGoukei);		//精算客単価

	return true;
}

//O客数・O金額・O客単価の合計を算出
function afOkyakuTan(){

var jCount = frmMeisai.hidTimeCnt.value;
var jIdx = 0;
var jObject;
var jObject2;
var jValue;
var jValue2;
var jKyaku = 0;
var jKingaku = 0;
var jTankaKei;
	
	while (jIdx < jCount){	
		
		jObject = document.frmMeisai.elements['txtOkyaku' + jIdx]
		if (afDeleteCanma(jObject) == false){return false;}	//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
		jValue = jObject.value;
		jObject.value  = cfChgNumToStr(jObject.value);		//ｶﾝﾏ編集して戻す

		jObject2 = document.frmMeisai.elements['txtOkin' + jIdx]
		if (afDeleteCanma(jObject2) == false){return false;}//数値ﾁｪｯｸ & ｶﾝﾏ編集はずす
		jValue2 = jObject2.value;
		jObject2.value = cfChgNumToStr(jObject2.value);		//ｶﾝﾏ編集して戻す

		jKyaku   = parseInt(jKyaku*J_CNT5 + jValue*J_CNT5)/J_CNT5;		//見出し客数
		jKingaku = parseInt(jKingaku*J_CNT9 + jValue2*J_CNT9)/J_CNT9;	//見出し金額

		jIdx ++
	}

	$("#midOkyaku").html(cfChgNumToStr(jKyaku));	//オーダー客数合計
	$("#midOkin").html(cfChgNumToStr(jKingaku));	//オーダー金額合計
	
	jTankaKei = jKingaku / jKyaku;				//精算客単価計
	jTankaKei = Math.round( parseInt(jTankaKei*J_CNT9)/J_CNT9 )	//四捨五入
	jTankaKei = cfChgNumToStr(jTankaKei);		//ｶﾝﾏ編集
	if (jKyaku==0 || jKingaku==0){jTankaKei=0}
	$("#midOtan").html(jTankaKei);	//オーダー客単価計
	return true;
}



//★★★更新時入力ﾁｪｯｸ用関数★★★

//入力ﾁｪｯｸ関数
function afCheckNumber(vObject , vKeta){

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
		vObject.value = cfChgNumToStr(vObject.value);
		return false;
	}
	//正数ﾁｪｯｸ
	if (afPluschk(vObject)==false){
		vObject.value = cfChgNumToStr(vObject.value);
		return false;
	}
	//ｶﾝﾏ編集に戻す
	vObject.value = cfChgNumToStr(vObject.value);

	return true;
}

//正数ﾁｪｯｸ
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



//入力ﾁｪｯｸ
function afTourokuChk(){
	
var jCount = document.frmMeisai.hidTimeCnt.value;
var jIdx = 0;
var jObject;
	
	while (jIdx < jCount){
		
		//精算時間組数
		jObject = document.frmMeisai.elements['txtSkumi' + jIdx]
		if (afCheckNumber(jObject , 6)==false){return false;}

		//精算時間客数
		jObject = document.frmMeisai.elements['txtSkyaku' + jIdx]
		if (afCheckNumber(jObject , 6)==false){return false;}

		//精算時間金額
		jObject = document.frmMeisai.elements['txtSkin' + jIdx]
		if (afCheckNumber(jObject , 9)==false){return false;}

		//オーダー時間組数
		jObject = document.frmMeisai.elements['txtOkumi' + jIdx]
		if (afCheckNumber(jObject , 6)==false){return false;}

		//オーダー時間客数
		jObject = document.frmMeisai.elements['txtOkyaku' + jIdx]
		if (afCheckNumber(jObject , 6)==false){return false;}

		//オーダー時間金額
		jObject = document.frmMeisai.elements['txtOkin' + jIdx]
		if (afCheckNumber(jObject , 9)==false){return false;}

		jIdx++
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