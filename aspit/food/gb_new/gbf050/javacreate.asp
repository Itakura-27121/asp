<%
Sub asEditJAVA()
'************************************************************************
'*  関数名      : asEditJAVA
'*  機能概要    : JS文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/08/08 Ver 001 版数を001とする  by 山村
'*              : 2010/09/13 Rev 10.9.13 休憩時間重複チェック処理追加&単価①～④切捨て  by 土井
'*              : 2010/10/06 Rev 10.10.6 ｴﾗｰ時背景色変更処理を追加　by 神田
'*              : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'*              : Rev 12.10.27 時間は小数第3位で四捨五入するように修正 by 神田
'*              : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim apstrJava
Dim apintIdx
Dim apintIdx2
Dim xFromTime
Dim xToTime

	if agintCnt > 1 then 
		apstrJava="[xIdx]"
	else
		apstrJava=""
	end if

	call cfFmtPoint	
%>
<script Language="JavaScript">
<!--

function afFmtData(xValue,xKeta)
{
	if (xValue==0){
		return " ";}
	else{
		return cfFmtPoint(xValue,xKeta);}
}

function afKbnSet(xIdx)
{
	if (frmUpdate.txtSyukkin<%=apstrJava%>.value!="" && frmUpdate.txtTaikin<%=apstrJava%>.value!=""){
		if (Number(frmUpdate.txtKinmKbn<%=apstrJava%>.value)>=2){
			frmUpdate.txtKinmKbn<%=apstrJava%>.value=0;
			afKinmuKbn('0',xIdx);}}
	if (frmUpdate.txtSyukkin<%=apstrJava%>.value=="" && frmUpdate.txtTaikin<%=apstrJava%>.value==""){
		if (Number(frmUpdate.txtKinmKbn<%=apstrJava%>.value)<2){
			frmUpdate.txtKinmKbn<%=apstrJava%>.value=2;
			afKinmuKbn('2',xIdx);}}			
}

//勤務区分ｾｯﾄ
function afKinmuKbn(xValue,xIdx)
{
	switch (xValue){
	case "0":
		idKbn<%=apstrJava%>.innerText="通常";
		break;
	case "1":
		idKbn<%=apstrJava%>.innerText="休出";
		break;
	case "2":
		idKbn<%=apstrJava%>.innerText="公休";
		break;
	case "3":
		idKbn<%=apstrJava%>.innerText="有給";
		break;
	case "4":
		idKbn<%=apstrJava%>.innerText="代休";
		break;
	case "5":
		idKbn<%=apstrJava%>.innerText="欠勤";
		break;
	case "6":
		idKbn<%=apstrJava%>.innerText="忌引";
		break;
	default :
		idKbn<%=apstrJava%>.innerText="";}
}

<% Call csFuncIsNumeric%>

//入力ﾁｪｯｸ

function afCheck(jKbn)
{
var xIdx;
var xIdx2;
var xIdx3;
var xFlg;
var xMsg;
var xSyu;
var xTai;
var xKir;
var mFlg;

	afSaikeisan(frmCommand.hidLine.value);
	xFlg=false;
	xKir = frmUpdate.hidKirikaeTime.value;
	mFlg=false;
	
	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		
		//ins-sta Rev 5.3.9 by nishimura 勤怠締のデータをチェックしない
		if (frmUpdate.txtKinmKbn<%=apstrJava%>.type == "text"){
		//ins-end Rev 5.3.9
		
		//勤務区分妥当性ﾁｪｯｸ
		if (csFuncIsNumeric(frmUpdate.txtKinmKbn<%=apstrJava%>)==false){
			frmUpdate.txtKinmKbn<%=apstrJava%>.select();
			frmUpdate.txtKinmKbn<%=apstrJava%>.focus();
			return false;
			}
		
		if ((frmUpdate.txtKinmKbn<%=apstrJava%>.value<0 || frmUpdate.txtKinmKbn<%=apstrJava%>.value>6
			|| frmUpdate.txtKinmKbn<%=apstrJava%>.value=="") || 
			(frmUpdate.txtKinmKbn<%=apstrJava%>.value>1 && 
			 (frmUpdate.txtSyukkin<%=apstrJava%>.value!="" || frmUpdate.txtTaikin<%=apstrJava%>.value!="" || 
			  frmUpdate.txtRest1S<%=apstrJava%>.value!="" || frmUpdate.txtRest1E<%=apstrJava%>.value!="" || 
			  frmUpdate.txtRest2S<%=apstrJava%>.value!="" || frmUpdate.txtRest2E<%=apstrJava%>.value!="" || 
			  frmUpdate.txtRest3S<%=apstrJava%>.value!="" || frmUpdate.txtRest3E<%=apstrJava%>.value!="" ||
			  frmUpdate.txtCnt1<%=apstrJava%>.value!="" || frmUpdate.txtCnt2<%=apstrJava%>.value!="" ||
			  frmUpdate.txtCnt3<%=apstrJava%>.value!="" ))){

			alert("正しい勤務区分を入力してください");
			frmUpdate.txtKinmKbn<%=apstrJava%>.select();
			frmUpdate.txtKinmKbn<%=apstrJava%>.focus();
			return false;
			}
			if (frmUpdate.txtKinmKbn<%=apstrJava%>.value<2 && frmUpdate.hidWork<%=apstrJava%>.value<=0){
				xFlg = true;
				}
			else
			{
				if (frmUpdate.hidWork<%=apstrJava%>.value>0){
				//日付切替時間を跨いだ勤怠データには、Warning表示
				xSyu = frmUpdate.txtSyukkin<%=apstrJava%>.value;
				xTai = frmUpdate.txtTaikin<%=apstrJava%>.value;
				if (((xSyu==xTai)||((xSyu>=xTai)&&(xSyu<=xKir||xTai>=xKir))||(xSyu<xTai&&xSyu<=xKir&&xTai>=xKir))==true)
				{mFlg=true;}}
			}
			
		}

	}
	
	if (xFlg){
	if (confirm("エラーデータがありますが、更新してもよろしいですか？")){}
		else{return false;}}
	if (mFlg){
	if (confirm("日付跨ぎのデータがありますが、更新してもよろしいですか？")){}
		else{return false;}}
	if (jKbn==1){
		xMsg="変更していないデータも更新されますがよろしいですか？\n※最新の単価で人件費計算します"}
	else{
		xMsg="更新してもよろしいですか？"}
	if (confirm(xMsg)){
		parent.fraCommand.imgUpdateimg.setAttribute("disabled", true);
		parent.fraCommand.imgUpdateimg.src="../images/koushin_disable.gif";
		parent.fraCommand.imgAllUpdate.setAttribute("disabled", true);
		<% If Session("PROCID") = "GBF050" Then %>
		parent.fraCommand.imgAllUpdate.src="images/kyousei_disable.gif";
		<% Else %>
		parent.fraCommand.imgAllUpdate.src="../gbf050/images/kyousei_disable.gif";
		<% End If %>
		parent.fraCommand.imgSearchimg.setAttribute("disabled", true);
		parent.fraCommand.imgSearchimg.src="../images/kensakukaishi_disable.gif";

		frmUpdate.submit();}
	else{
		ajAllUpd(0);}
}


function afRestChk(xIdx){
		//出退勤勤時間チェック
		if (frmUpdate.txtSyukkin<%=apstrJava%>.value=="" && frmUpdate.txtTaikin<%=apstrJava%>.value!=""){
			return false;
			}
		if (frmUpdate.txtSyukkin<%=apstrJava%>.value!="" && frmUpdate.txtTaikin<%=apstrJava%>.value==""){
			return false;
			}
		//休憩時間チェック			
		if (frmUpdate.txtRest1S<%=apstrJava%>.value=="" && frmUpdate.txtRest1E<%=apstrJava%>.value!=""){
			return false;
			}
		if (frmUpdate.txtRest1S<%=apstrJava%>.value!="" && frmUpdate.txtRest1E<%=apstrJava%>.value==""){
			return false;
			}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value!="" && frmUpdate.txtRest1E<%=apstrJava%>.value==""){
			return false;
			}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value=="" && frmUpdate.txtRest2E<%=apstrJava%>.value!=""){
			return false;
			}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value!="" && frmUpdate.txtRest2E<%=apstrJava%>.value==""){
			return false;
			}
		if (frmUpdate.txtRest3S<%=apstrJava%>.value!="" && frmUpdate.txtRest2E<%=apstrJava%>.value==""){
			return false;
			}
		if (frmUpdate.txtRest3S<%=apstrJava%>.value=="" && frmUpdate.txtRest3E<%=apstrJava%>.value!=""){
			return false;
			}
		if (frmUpdate.txtRest3S<%=apstrJava%>.value!="" && frmUpdate.txtRest3E<%=apstrJava%>.value==""){
			return false;
			}
		//出勤時間・退勤時間省略時
		if (frmUpdate.txtSyukkin<%=apstrJava%>.value=="" && frmUpdate.txtTaikin<%=apstrJava%>.value==""){
			return false;
		}
		//データ妥当性チェック
		//休憩時間が勤務時間中かチェック
		if (frmUpdate.txtRest1S<%=apstrJava%>.value != ""){
			if (afInTime(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,frmUpdate.txtRest1S<%=apstrJava%>.value,frmUpdate.txtRest1E<%=apstrJava%>.value) == false){
				return false;
			}
		}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value != ""){
			if (afInTime(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,frmUpdate.txtRest2S<%=apstrJava%>.value,frmUpdate.txtRest2E<%=apstrJava%>.value) == false){
				return false;
			}
		}
		if (frmUpdate.txtRest3S<%=apstrJava%>.value != ""){
			if (afInTime(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,frmUpdate.txtRest3S<%=apstrJava%>.value,frmUpdate.txtRest3E<%=apstrJava%>.value) == false){
				return false;
			}
		}
		//休憩時間が重複していないかチェック
		if (frmUpdate.txtRest1S<%=apstrJava%>.value != "" && frmUpdate.txtRest2S<%=apstrJava%>.value != ""){
			if (afInTime2(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,frmUpdate.txtRest1S<%=apstrJava%>.value,frmUpdate.txtRest1E<%=apstrJava%>.value,frmUpdate.txtRest2S<%=apstrJava%>.value,frmUpdate.txtRest2E<%=apstrJava%>.value) == false){
				return false;
			}
		}
//		if (frmUpdate.txtRest1S<%=apstrJava%>.value != "" && frmUpdate.txtRest3S<%=apstrJava%>.value != ""){
//			if (afInTime2(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,frmUpdate.txtRest1S<%=apstrJava%>.value,frmUpdate.txtRest1E<%=apstrJava%>.value,frmUpdate.txtRest3S<%=apstrJava%>.value,frmUpdate.txtRest3E<%=apstrJava%>.value) == false){
//				return false;
//			}
//		}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value != "" && frmUpdate.txtRest3S<%=apstrJava%>.value != ""){
			if (afInTime2(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,frmUpdate.txtRest2S<%=apstrJava%>.value,frmUpdate.txtRest2E<%=apstrJava%>.value,frmUpdate.txtRest3S<%=apstrJava%>.value,frmUpdate.txtRest3E<%=apstrJava%>.value) == false){
				return false;
			}
		}
		//休憩時間を順番に入力しているか？
		if ((frmUpdate.txtRest1S<%=apstrJava%>.value == "") && 
				(frmUpdate.txtRest2S<%=apstrJava%>.value != "" || frmUpdate.txtRest3S<%=apstrJava%>.value != "")){
			return false;
		}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value == "" && frmUpdate.txtRest3S<%=apstrJava%>.value != ""){
			return false;
		}
		if (frmUpdate.txtRest2S<%=apstrJava%>.value == "" && frmUpdate.txtRest3S<%=apstrJava%>.value == ""){
			return true;
		}
		
}

//HTML表示時起動Java
function afOnloadJava(apIdx)
{
var xIdx
var xCnt
	
	afSendSyainNm();
	if (Number(apIdx)==1){
		afCountSyukkin();
		afTimeKeisan();
		afCountKei();
		}

	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		if (frmUpdate.txtKinmKbn<%=apstrJava%>.type=='text'){
			frmUpdate.txtKinmKbn<%=apstrJava%>.select();
			frmUpdate.txtKinmKbn<%=apstrJava%>.focus();
			ajImgOn();
			return;}}
	ajImgOff();	
}

function ajImgOn(){
	parent.fraCommand.imgUpdateimg.removeAttribute("disabled");
	parent.fraCommand.imgUpdateimg.src="../images/koushin.gif";
	parent.fraCommand.imgSearchimg.removeAttribute("disabled");
	parent.fraCommand.imgSearchimg.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgAllUpdate.removeAttribute("disabled");
	<% If Session("PROCID") = "GBF050" Then %>
	parent.fraCommand.imgAllUpdate.src="images/kyousei.gif";
	<% Else %>
	parent.fraCommand.imgAllUpdate.src="../gbf050/images/kyousei.gif";
	<% End If %>
	parent.fraCommand.asWinClose();
}

function ajImgOff(){
	parent.fraCommand.imgUpdateimg.setAttribute("disabled", true);
	parent.fraCommand.imgUpdateimg.src="../images/koushin_disable.gif";
	parent.fraCommand.imgSearchimg.removeAttribute("disabled");
	parent.fraCommand.imgSearchimg.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgAllUpdate.setAttribute("disabled", true);
	<% If Session("PROCID") = "GBF050" Then %>
	parent.fraCommand.imgAllUpdate.src="images/kyousei_disable.gif";
	<% Else %>
	parent.fraCommand.imgAllUpdate.src="../gbf050/images/kyousei_disable.gif";
	<% End If %>
	parent.fraCommand.asWinClose();
}

function ajAllUpd(jVal){
	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		if (frmUpdate.txtKinmKbn<%=apstrJava%>.type=='text' && frmUpdate.txtKinmKbn<%=apstrJava%>.value<=1){
			frmUpdate.hidUpCtrl<%=apstrJava%>.value=jVal;}
	}
}

//時間数計算(合計)
function afTimeKeisan()
{
var xIdx
var xCnt0
var xCnt1
var xCnt2
var xCnt3
var xCnt4
	
	xCnt0=0;
	xCnt1=0;
	xCnt2=0;
	xCnt3=0;
	xCnt4=0;
	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		
		xCnt1=Number(xCnt1)+Number(frmUpdate.hidTanFull1<%=apstrJava%>.value);
		xCnt2=Number(xCnt2)+Number(frmUpdate.hidTanFull2<%=apstrJava%>.value);
		xCnt3=Number(xCnt3)+Number(frmUpdate.hidTanFull3<%=apstrJava%>.value);
		xCnt4=Number(xCnt4)+Number(frmUpdate.hidTanFull4<%=apstrJava%>.value);
		xCnt0=Math.round((Number(xCnt0)+Number(frmUpdate.hidTanFull1<%=apstrJava%>.value)+Number(frmUpdate.hidTanFull2<%=apstrJava%>.value)+Number(frmUpdate.hidTanFull3<%=apstrJava%>.value)+Number(frmUpdate.hidTanFull4<%=apstrJava%>.value))*100)/100;
	}
	
	idWork.innerText = cfFmtPoint(String(xCnt0),2);	//実働時間
	idTan1.innerText = cfFmtPoint(String(Math.round(xCnt1 * 100)/100),2);	//単価1時間
	idTan2.innerText = cfFmtPoint(String(Math.round(xCnt2 * 100)/100),2);	//単価2時間
	idTan3.innerText = cfFmtPoint(String(Math.round(xCnt3 * 100)/100),2);	//単価3時間
	idTan4.innerText = cfFmtPoint(String(Math.round(xCnt4 * 100)/100),2);	//単価4時間

}

//出勤日数・出勤人数計算
function afCountSyukkin()
{
var xIdx
var xCnt
var xErr
	xCnt=0;
	xErr=0;
	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		if (frmUpdate.txtKinmKbn<%=apstrJava%>.value<=1 && frmUpdate.txtKinmKbn<%=apstrJava%>.value!=""){
			xCnt++;}
		if ((frmUpdate.txtKinmKbn<%=apstrJava%>.value<=1 && frmUpdate.hidWork<%=apstrJava%>.value==0) || 
			(frmUpdate.txtKinmKbn<%=apstrJava%>.value>1 && 
			 (frmUpdate.txtSyukkin<%=apstrJava%>.value!="" || frmUpdate.txtTaikin<%=apstrJava%>.value!="" || 
			  frmUpdate.txtRest1S<%=apstrJava%>.value!="" || frmUpdate.txtRest1E<%=apstrJava%>.value!="" || 
			  frmUpdate.txtRest2S<%=apstrJava%>.value!="" || frmUpdate.txtRest2E<%=apstrJava%>.value!="" || 
			  frmUpdate.txtRest3S<%=apstrJava%>.value!="" || frmUpdate.txtRest3E<%=apstrJava%>.value!=""))) {
			xErr++;}}
	idErr.innerText = xErr ;
	idSu.innerText = xCnt ;
}

function afDefaultSet(xIdx)
{
	frmUpdate.hidTan1<%=apstrJava%>.value=0;
	frmUpdate.hidTan2<%=apstrJava%>.value=0;
	frmUpdate.hidTan3<%=apstrJava%>.value=0;
	frmUpdate.hidTan4<%=apstrJava%>.value=0;
	frmUpdate.hidRest1<%=apstrJava%>.value = 0;
	frmUpdate.hidRest2<%=apstrJava%>.value = 0;
	frmUpdate.hidRest3<%=apstrJava%>.value = 0;
	frmUpdate.hidWork<%=apstrJava%>.value = 0;

	frmUpdate.hidRestFull1<%=apstrJava%>.value=0;
	frmUpdate.hidRestFull2<%=apstrJava%>.value=0;
	frmUpdate.hidRestFull3<%=apstrJava%>.value=0;
	frmUpdate.hidTanFull1<%=apstrJava%>.value=0;
	frmUpdate.hidTanFull2<%=apstrJava%>.value=0;
	frmUpdate.hidTanFull3<%=apstrJava%>.value=0;
	frmUpdate.hidTanFull4<%=apstrJava%>.value=0;
	afSetDisplay(xIdx);
}

//勤務時間再計算
function afSaikeisan(xIdx)
{
var xIndx1;
var xIndx2;
var xKinmTime;

	if (xIdx+""==""){return}
	if (afRestChk(xIdx)==false){afDefaultSet(xIdx);return}
	
	// 単価時間計算変更
	if (afSetTankaTimes(xIdx)==false){return}
	
	afSetDisplay(xIdx);
}

function afSetDisplay(xIdx)
{
	idTanka1<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan1<%=apstrJava%>.value),2);
	idTanka2<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan2<%=apstrJava%>.value),2);
	idTanka3<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan3<%=apstrJava%>.value),2);
	idTanka4<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan4<%=apstrJava%>.value),2);
	idJitudo<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidWork<%=apstrJava%>.value),2);

//--add sta Rev 10.10.6---
	//背景色の変更
	asjErrBGColorSet(xIdx);
//--add end Rev 10.10.6---

}

//--add sta Rev 10.10.6---
//ｴﾗｰ時背景色変更処理
function asjErrBGColorSet(xIdx)
{
    var listRow = document.getElementById("listRow_" + xIdx);
    var kinmuKubun = frmUpdate.txtKinmKbn<%=apstrJava%>.value;
    var jitsudo = idJitudo<%=apstrJava%>.innerText - 0;
	if ((kinmuKubun == 0 || kinmuKubun == 1) && jitsudo == 0) {
		//勤務区分が通常または休出で、実労働時間が0の場合：エラー背景色にする
		listRow.style.backgroundColor = "<%=P_CON_ERR_TABLE%>";
	} else {
		//正常時の背景色に戻す
		listRow.style.backgroundColor = $("#hidDefaultBGColor" + xIdx).val();
	}
}
//--add end Rev 10.10.6---

//時間丸め
function afTimeRound(xCtl,xRndTime,xRndFlg)
{
var xCnt;
var xMin;
var xHour;
var xFlg;
var xTmpH;
var xTmpM;

	if (xCtl.value.substr(0,1)=="."){
		xCtl.value= "0" + xCtl.value;}

	if (xCtl.value.search(":")!=-1){
		var tmpTime = xCtl.value.split(":");
		xTmpH=tmpTime[0];
		xTmpM=tmpTime[1];}
	else{
		switch (xCtl.value.length){
		case 1:
			xTmpH=xCtl.value;
			xTmpM=0;
			break;
		case 2:
			xTmpH=xCtl.value;
			xTmpM=0;
			break;
		case 3:
			xTmpH=xCtl.value.substr(0,1);
			xTmpM=xCtl.value.substr(1,2);
			break;
		case 4:
			xTmpH=xCtl.value.substr(0,2);
			xTmpM=xCtl.value.substr(2,2);
			break;
		default :
			xTmpH=99;
			xTmpM=99;
		}}

	xFlg=false;
	
	if (xCtl.value==""){return true}
	if (isNaN(xTmpH) || isNaN(xTmpM)){xFlg=true}
	if (Number(xTmpH)<0 || Number(xTmpH)>23){xFlg=true}
	if (Number(xTmpM)<0 || Number(xTmpM)>59){xFlg=true}
	if (xFlg){
		alert("正しい時間を入力してください")
		xCtl.value="";
		xCtl.focus();
		return false;}
	
	xHour = Number(xTmpH);
	xCnt = 60 / xRndTime;
	
	for (i=0;i<xCnt;i++){
		
		if (xRndFlg==1){
			if (Number(xTmpM)>=i*xRndTime && Number(xTmpM)<(i+1)*xRndTime){							
				xMin = i*xRndTime;
				break;}}
		else{
			xMin=0;
			if (Number(xTmpM)>i*xRndTime && Number(xTmpM)<=(i+1)*xRndTime){
				xMin = (i+1)*xRndTime;
				if (Number(xMin)==60){
					xHour = xHour + 1;
					xMin = 0;
					if (Number(xHour)==24){xHour=0}}
				break;}}afSaikeisan
	}
	xHour = "0" + String(xHour);
	xMin = "0" + String(xMin);
	xCtl.value = xHour.substr(xHour.length-2,2) + ":" + xMin.substr(xMin.length-2,2);
	return true;
}

//社員名称ｾｯﾄ
function afSendSyainNm()
{
	if (parent.fraSearch.frmSearch.txtSyainCd.value==""){
		parent.fraSearch.idSyainNm.innerText = "";}
	parent.fraSearch.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
}

//ins-sta Rev 5.3.9 by nishimura
//ｶｳﾝﾄ1～3計表示
function afCountKei()
{
var xIdx
	var xCnt1
	var xCnt2
	var xCnt3
	xCnt1=0;
	xCnt2=0;
	xCnt3=0;
	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		xCnt1 += Number(frmUpdate.txtCnt1<%=apstrJava%>.value);
		xCnt2 += Number(frmUpdate.txtCnt2<%=apstrJava%>.value);
		xCnt3 += Number(frmUpdate.txtCnt3<%=apstrJava%>.value);
	}
	idCnt1.innerText = xCnt1 ;
	idCnt2.innerText = xCnt2 ;
	idCnt3.innerText = xCnt3 ;
	
}
//時間計算
function afGetTimes(xTime_Fr,xTime_To){	
	var xTimes
	var xTimes_4
	var xDate
	
	//system日付取得
	Date_Fr = new Date();
	Date_To = new Date();

	//時間範囲をセット
	Date_Fr.setHours(Number(xTime_Fr.substr(0,2)),Number(xTime_Fr.substr(3,2)),0,0);
	Date_To.setHours(Number(xTime_To.substr(0,2)),Number(xTime_To.substr(3,2)),0,0);
		
	//日跨ぎの場合
	if (Date_Fr > Date_To){
		//前日をｾｯﾄ
		xDate = Date_Fr.getDate();
		xDate -= 1;
		Date_Fr.setDate(xDate);
	}
	
	//時間差取得
	xTimes = (Date_To - Date_Fr) / (60*60*1000);
	
	//小数第5位を四捨五入
	xTimes_4 = Math.round(xTimes * 10000) / 10000;
	
	return xTimes_4;
	
}

//単価時間帯毎の時間計算
function afSetTankaTimes(xIdx){
	var xLoop_Idx;
	var xLoop_Idx2;
	var xTime_Fr;
	var xTime_To;
	var xTime_Sta;
	var xTime_End;
	var xSyoriCnt;
	var xTime_MaxCnt;
	xTimeKei = new Array(4);
	xTimeRestKei = new Array(4);
	
	//２次元配列定義
	xTimes = new Array(4);
	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){
		xTimeKei[xLoop_Idx] = 0;
		xTimeRestKei[xLoop_Idx] = 0;
		xTimes[xLoop_Idx] = new Array(4);
		for (xLoop_Idx2=1;xLoop_Idx2<=4;xLoop_Idx2++){
			xTimes[xLoop_Idx][xLoop_Idx2] = 0;
		}
	}
	//画面項目格納用変数
	var xSyukkin;			
	var xTaikin;
	xRestS = new Array(3);
	xRestE = new Array(3);
	xTankaTime = new Array(4);
	xTankaTimeIdx = new Array(4);

	//出勤時間・退勤時間・休憩時間１～３・単価時間１～４・単価時間ｲﾝﾃﾞｯｸｽ１～４取得
	xSyukkin = frmUpdate.txtSyukkin<%=apstrJava%>.value;
	xTaikin = frmUpdate.txtTaikin<%=apstrJava%>.value;
	xRestS[1] = frmUpdate.txtRest1S<%=apstrJava%>.value;
	xRestE[1] = frmUpdate.txtRest1E<%=apstrJava%>.value;
	xRestS[2] = frmUpdate.txtRest2S<%=apstrJava%>.value;
	xRestE[2] = frmUpdate.txtRest2E<%=apstrJava%>.value;
	xRestS[3] = frmUpdate.txtRest3S<%=apstrJava%>.value;
	xRestE[3] = frmUpdate.txtRest3E<%=apstrJava%>.value;
	xTankaTime[1] = frmUpdate.hidTime1<%=apstrJava%>.value;
	xTankaTime[2] = frmUpdate.hidTime2<%=apstrJava%>.value;
	xTankaTime[3] = frmUpdate.hidTime3<%=apstrJava%>.value;
	xTankaTime[4] = frmUpdate.hidTime4<%=apstrJava%>.value;
	xTankaTimeIdx[1] = frmUpdate.hidTimeIdx1<%=apstrJava%>.value;
	xTankaTimeIdx[2] = frmUpdate.hidTimeIdx2<%=apstrJava%>.value;
	xTankaTimeIdx[3] = frmUpdate.hidTimeIdx3<%=apstrJava%>.value;
	xTankaTimeIdx[4] = frmUpdate.hidTimeIdx4<%=apstrJava%>.value;
	
	//単価設定数の取得
	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){
		if (xTankaTime[xLoop_Idx]!=""){
			xTime_MaxCnt = xLoop_Idx;
		}
	}

	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){	
	
		switch (xLoop_Idx){
		case 1:
			//出勤時間・退勤時間の単価時間を求める
			xTime_Fr = xSyukkin;
			xTime_To = xTaikin;
			break;
		default:
			//休憩時間１～３の単価時間を求める
			xTime_Fr = xRestS[xLoop_Idx - 1];
			xTime_To = xRestE[xLoop_Idx - 1];
			break;
		}

		//---------------------単価時間判定処理--------------------------//
		//正しい時間範囲が入力されている時
		if (xTime_Fr != "" && xTime_To != ""){
			
			//単価時間１のみを設定している場合
			if (xTankaTime[2] ==""){
				
				//時間数を加算
				xTimes[xLoop_Idx][xTankaTimeIdx[1]] += afGetTimes(xTime_Fr,xTime_To);
			}
			else {
				
				xSyoriCnt = 0;
				xTime_Sta = xTime_Fr;		//開始時間検索結果
				xTime_End = "";				//終了時間検索結果
				
				//終了時間検索結果が終了時間と一致するまでLoop
				while (xTime_End != xTime_To){


					xSyoriCnt += 1;			//処理ｶｳﾝﾄUp
					
					//検索開始時間セット
					if (xTime_End != ""){
						xTime_Sta = xTime_End;
					}
					
					//単価時間１と比較
					if (xTime_Sta < xTankaTime[1]){
						
						if (xTime_Sta <= xTime_To && (xTime_To < xTankaTime[1])){
							//～終了時間をセット
							xTime_End = xTime_To;
						}
						else {
							//～単価時間１をセット
							xTime_End = xTankaTime[1];
						}
						//単価時間Max時間数を加算
						xTimes[xLoop_Idx][xTankaTimeIdx[xTime_MaxCnt]] += afGetTimes(xTime_Sta,xTime_End);
					}
					
					else {
					
						//単価時間１・２と比較
						if (xTankaTime[1] <= xTime_Sta && xTime_Sta < xTankaTime[2]){ 

							if (xTime_Sta <= xTime_To && xTankaTime[1] <= xTime_To && xTime_To < xTankaTime[2]){ 
								//～終了時間をセット
								xTime_End = xTime_To;
							}
							else {
								//～単価時間２をセット
								xTime_End = xTankaTime[2];
							}
							//時間数を加算
							xTimes[xLoop_Idx][xTankaTimeIdx[1]] += afGetTimes(xTime_Sta,xTime_End);
						}

						else {
							
							//単価時間２・３と比較
							if ((xTankaTime[2] <= xTime_Sta && xTime_Sta < xTankaTime[3]) || 
									(xTankaTime[3] == "")){ 

								if ((xTime_Sta <= xTime_To && xTankaTime[2] <= xTime_To && xTime_To < xTankaTime[3]) ||
										(xTankaTime[3] == "" && (xTime_Sta <= xTime_To || (xTime_Sta > xTime_To && xTime_To < xTankaTime[1])))){ 
									//～終了時間をセット
									xTime_End = xTime_To;
								}
								else {
									if (xTankaTime[3] != ""){
										//～単価時間３をセット
										xTime_End = xTankaTime[3];
									}
									else {
										//～単価時間１をセット
										xTime_End = xTankaTime[1];
									}
								}
								//時間数を加算
								xTimes[xLoop_Idx][xTankaTimeIdx[2]] += afGetTimes(xTime_Sta,xTime_End);
							}
							
							else {
							
								//単価時間３・４と比較
								if ((xTankaTime[3] <= xTime_Sta && xTime_Sta < xTankaTime[4]) || 
										(xTankaTime[4] == "")){ 

									if ((xTime_Sta <= xTime_To && xTankaTime[3] <= xTime_To && xTime_To < xTankaTime[4]) ||
											(xTankaTime[4] == "" && (xTime_Sta <= xTime_To || (xTime_Sta > xTime_To && xTime_To < xTankaTime[1])))){ 
										//～終了時間をセット
										xTime_End = xTime_To;
									}
									else {
										if (xTankaTime[4] != ""){
											//～単価時間４をセット
											xTime_End = xTankaTime[4];
										}
										else {
											//～単価時間１をセット
											xTime_End = xTankaTime[1];
										}
									}
									//時間数を加算
									xTimes[xLoop_Idx][xTankaTimeIdx[3]] += afGetTimes(xTime_Sta,xTime_End);
								}
								
								else {
									
									//単価時間１と比較
									if (xTime_To < xTankaTime[1] || xTime_Sta <= xTime_To){
										//～終了時間をセット
										xTime_End = xTime_To;
									}
									else {
										//～単価時間１をセット
										xTime_End = xTankaTime[1];
									}
									//単価時間Max時間数を加算
									xTimes[xLoop_Idx][xTankaTimeIdx[xTime_MaxCnt]] += afGetTimes(xTime_Sta,xTime_End);
								}
							}
						}
					
						if (xSyoriCnt >=10){
							alert("単価時間設定でエラーが発生しました");
							return false;}
							
					}	
				}
			
			}
		}

	}
	//---------------------------------------------------------------//

	//勤務時間を集計
	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){
		for (xLoop_Idx2=1;xLoop_Idx2<=4;xLoop_Idx2++){
			if (xLoop_Idx == 1){
				//出勤～退勤時間を加算
				xTimeKei[xLoop_Idx2] += xTimes[xLoop_Idx][xLoop_Idx2];
			}
			else {
				//休憩時間を加算
				xTimeRestKei[xLoop_Idx2] += xTimes[xLoop_Idx][xLoop_Idx2];
				//休憩時間１・２・３を減算
				xTimeKei[xLoop_Idx2] -= xTimes[xLoop_Idx][xLoop_Idx2];
			}
		}
	}
		
	//単価時間帯毎の時間を画面にセット
	//単価時間 小数第4位
	frmUpdate.hidTanFull1<%=apstrJava%>.value = xTimeKei[1];
	frmUpdate.hidTanFull2<%=apstrJava%>.value = xTimeKei[2];
	frmUpdate.hidTanFull3<%=apstrJava%>.value = xTimeKei[3];
	frmUpdate.hidTanFull4<%=apstrJava%>.value = xTimeKei[4];
	//単価時間 小数第2位
//	frmUpdate.hidTan1<%=apstrJava%>.value = Math.floor(xTimeKei[1] * 100) / 100;
//	frmUpdate.hidTan2<%=apstrJava%>.value = Math.floor(xTimeKei[2] * 100) / 100;
//	frmUpdate.hidTan3<%=apstrJava%>.value = Math.floor(xTimeKei[3] * 100) / 100;
//	frmUpdate.hidTan4<%=apstrJava%>.value = Math.floor(xTimeKei[4] * 100) / 100;
	//         小数第3位を四捨五入に変更
	frmUpdate.hidTan1<%=apstrJava%>.value = Math.round(xTimeKei[1] * 100) / 100;
	frmUpdate.hidTan2<%=apstrJava%>.value = Math.round(xTimeKei[2] * 100) / 100;
	frmUpdate.hidTan3<%=apstrJava%>.value = Math.round(xTimeKei[3] * 100) / 100;
	frmUpdate.hidTan4<%=apstrJava%>.value = Math.round(xTimeKei[4] * 100) / 100;
	//休憩時間 小数第4位
	frmUpdate.hidRestFull1<%=apstrJava%>.value = xTimeRestKei[1];
	frmUpdate.hidRestFull2<%=apstrJava%>.value = xTimeRestKei[2];
	frmUpdate.hidRestFull3<%=apstrJava%>.value = xTimeRestKei[3];
	//休憩時間 小数第2位
//	frmUpdate.hidRest1<%=apstrJava%>.value = Math.floor(xTimeRestKei[1] * 100) / 100;
//	frmUpdate.hidRest2<%=apstrJava%>.value = Math.floor(xTimeRestKei[2] * 100) / 100;
//	frmUpdate.hidRest3<%=apstrJava%>.value = Math.floor(xTimeRestKei[3] * 100) / 100;
	//         小数第3位を四捨五入に変更
	frmUpdate.hidRest1<%=apstrJava%>.value = Math.round(xTimeRestKei[1] * 100) / 100;
	frmUpdate.hidRest2<%=apstrJava%>.value = Math.round(xTimeRestKei[2] * 100) / 100;
	frmUpdate.hidRest3<%=apstrJava%>.value = Math.round(xTimeRestKei[3] * 100) / 100;
	//実働時間を画面にセット 小数第2位(小数第3位を切捨)
//	frmUpdate.hidWork<%=apstrJava%>.value = Math.floor((xTimeKei[1]+xTimeKei[2]+xTimeKei[3]+xTimeKei[4]) * 100) / 100;
	//         小数第3位を四捨五入に変更
	frmUpdate.hidWork<%=apstrJava%>.value = Math.round((xTimeKei[1]+xTimeKei[2]+xTimeKei[3]+xTimeKei[4]) * 100) / 100;
	
	return true;
	
}

//時間の重複チェック
//引数例）出勤時間、退勤時間、休憩開始時間、休憩終了時間
function afInTime(xOutTime_Fr,xOutTime_To,xInTime_Fr,xInTime_To){	
	var HH;
	
	HH = 0;
	
	//出勤時間 > 退勤時間
	if (xOutTime_Fr > xOutTime_To){
		
		//退勤時間に24時間加算
		HH = Number(xOutTime_To.substr(0,2)) + 24;
		xOutTime_To = String(HH) + xOutTime_To.substr(2,3);
		
		//休憩開始時間 > 休憩終了時間
		if (xInTime_Fr > xInTime_To){
		
			//休憩終了時間に24時間加算
			HH = Number(xInTime_To.substr(0,2)) + 24;
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
					
		}
		else {
		
			//休憩終了時間 < 出勤時間
			if (xInTime_To < xOutTime_Fr){
				
				//休憩開始時間24時間加算
				HH = Number(xInTime_Fr.substr(0,2)) + 24;
				xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
				
				//休憩終了時間に24時間加算
				HH = Number(xInTime_To.substr(0,2)) + 24;
				xInTime_To = String(HH) + xInTime_To.substr(2,3);
			}
			
		}
	}
	
	//出勤時間<=休憩開始時間<=休憩終了時間<=退勤時間
	if ((xInTime_Fr <= xInTime_To) && (xOutTime_Fr <= xInTime_Fr) && (xInTime_To <= xOutTime_To)){
		return true;
	}			
	else {
		return false;
	}
	
}

//休憩時間の重複チェック
//引数例）休憩開始時間①、休憩終了時間①、休憩開始時間②、休憩終了時間②
function afInTime2(xStartTime_Fr,xEndTime_To,xOutTime_Fr,xOutTime_To,xInTime_Fr,xInTime_To){	
	var HH;
	
	HH = 0;	

	//休憩時間1と2のチェック
	if( (xStartTime_Fr > xEndTime_To) && (xOutTime_Fr > xOutTime_To)) {
		//退勤時間に24時間加算
		HH = Number(xOutTime_To.substr(0,2)) + 24;
		xOutTime_To = String(HH) + xOutTime_To.substr(2,3);
		HH = Number(xInTime_Fr.substr(0,2)) + 24;
		xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
		HH = Number(xInTime_To.substr(0,2)) + 24;
		xInTime_To = String(HH) + xInTime_To.substr(2,3);
	}
	if ((xStartTime_Fr > xEndTime_To) && (xOutTime_To > xInTime_Fr)) {
		//退勤時間に24時間加算
		HH = Number(xInTime_Fr.substr(0,2)) + 24;
		if (HH <= 33) {
			xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
		}
		HH = Number(xInTime_To.substr(0,2)) + 24;
		if (HH <= 33) {
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
		}
	}			
	if ((xStartTime_Fr > xEndTime_To) && (xInTime_Fr > xInTime_To)) {
		//退勤時間に24時間加算
		HH = Number(xInTime_To.substr(0,2)) + 24;
		xInTime_To = String(HH) + xInTime_To.substr(2,3);
	}			
		
	//休憩開始①<=休憩終了①<=休憩開始②<=休憩終了②	
	if ((xOutTime_Fr <= xOutTime_To) && (xOutTime_To <= xInTime_Fr) && (xInTime_Fr <= xInTime_To)){
		return true;
	}			
	else {
		return false;
	}
	
}

//ｶｳﾝﾄ1～3チェック
function afChkCnt(xIdx,xCntIdx) {

	//数値ﾁｪｯｸ
	switch (xCntIdx){
	case 1:
		if (csFuncIsNumeric(frmUpdate.txtCnt1<%=apstrJava%>)==false){
			frmUpdate.txtCnt1<%=apstrJava%>.select();
			frmUpdate.txtCnt1<%=apstrJava%>.focus();
			return false;
		}
		break;	
	case 2:
		if (csFuncIsNumeric(frmUpdate.txtCnt2<%=apstrJava%>)==false){
			frmUpdate.txtCnt2<%=apstrJava%>.select();
			frmUpdate.txtCnt2<%=apstrJava%>.focus();
			return false;
		}
		break;	
	case 3:
		if (csFuncIsNumeric(frmUpdate.txtCnt3<%=apstrJava%>)==false){
			frmUpdate.txtCnt3<%=apstrJava%>.select();
			frmUpdate.txtCnt3<%=apstrJava%>.focus();
			return false;
		}
		break;	
	}
}


//シフト反映ボタン押下
function afShiftHanei()
{
	if(confirm("シフトデータを反映します(入力済み勤怠データには反映しません)。\nよろしいですか？"))
	{
		// ajaxでデータ取得し反映する。
		getShiftData(0);
	} else {
		return false;
	}
}

//シフト上書反映ボタン押下
function afShiftUwagakiHanei()
{
	if(confirm("シフトデータを反映します(入力済み勤怠データを含みます)。\nよろしいですか？"))
	{
		// ajaxでデータ取得し反映する。
		getShiftData(1);
	} else {
		return false;
	}
}

//シフトデータ取得
function getShiftData(xFlg)
{
	var idx;
	var Cnt = <%=agintCnt%>

	var arrTxtRest1S = new Array(<%=agintCnt%>)
	var arrTxtRest1E = new Array(<%=agintCnt%>)
	var arrTxtRest2S = new Array(<%=agintCnt%>)
	var arrTxtRest2E = new Array(<%=agintCnt%>)
	var arrTxtRest3S = new Array(<%=agintCnt%>)
	var arrTxtRest3E = new Array(<%=agintCnt%>)

	//検索中POPUP表示
	parent.fraCommand.ShowWaitWindow(2);
	
	//Ajax処理実行  timeoutの設定は3分
    $.ajaxSetup({timeout:180000, type:"GET"});

	for(idx = 0;idx< Cnt;idx++)
	{
		arrTxtRest1S[idx] = afSetSpace($("#txtRest1S_" + idx).val());
		arrTxtRest1E[idx] = afSetSpace($("#txtRest1E_" + idx).val());
		arrTxtRest2S[idx] = afSetSpace($("#txtRest2S_" + idx).val());
		arrTxtRest2E[idx] = afSetSpace($("#txtRest2E_" + idx).val());
		arrTxtRest3S[idx] = afSetSpace($("#txtRest3S_" + idx).val());
		arrTxtRest3E[idx] = afSetSpace($("#txtRest3E_" + idx).val());
	}		
	
    $("#divList").load
      ("list_ajax.asp"
         , {
         selKigyoList               : $("input[name='selKigyoList']").val()
         ,selTenpo                  : $("input[name='selTenpo']").val()
         ,selSearch                 : $("input[name='selSearch']").val()
         ,selKintai                 : "<%= Request("selKintai") %>"
         ,txtSyainCd                : "<%= aglngSyainCd %>"
         ,hidTenpoKbn               : "<%= agintTenpoKbn %>"
         ,hidKintaiKbn              : "<%= agintKintaiKbn %>"
         ,selYear                   : $("input[name='hidWorkDate']").val().slice(0,4)
         ,selMonth                  : $("input[name='hidWorkDate']").val().slice(5,7)
         ,selDay                    : $("input[name='hidWorkDate']").val().slice(-2)
         ,shiftHanei                : xFlg
         ,hidSyainCnt               : "<%=agintCnt-1%>"
         ,hidShiftHaneiBtnDispFlg	: $("input[name='hidShiftHaneiBtnDispFlg']").val()
         ,hidagintCnt               : "<%=agintCnt%>"
         <% Dim xIdx
         	For xIdx = 0 To agintCnt-1 %>
         ,hidSyainCd<%=xIdx%>       : $("#hidSyainCd<%=xIdx%>").val()
         ,hidSyainKbn<%=xIdx%>      : $("#hidSyainKbn<%=xIdx%>").val()
         ,txtSyukkin<%=xIdx%>       : $("#txtSyukkin<%=xIdx%>").val()
         ,hidWork<%=xIdx%>         : $("#hidWork<%=xIdx%>").val()
         ,hidTan1_<%=xIdx%>         : $("#hidTan1_<%=xIdx%>").val()
         ,hidTan2_<%=xIdx%>         : $("#hidTan2_<%=xIdx%>").val()
         ,hidTan3_<%=xIdx%>         : $("#hidTan3_<%=xIdx%>").val()
         ,hidTan4_<%=xIdx%>         : $("#hidTan4_<%=xIdx%>").val()
         ,hidRest1_<%=xIdx%>        : $("#hidRest1_<%=xIdx%>").val()
         ,hidRest2_<%=xIdx%>        : $("#hidRest2_<%=xIdx%>").val()
         ,hidRest3_<%=xIdx%>        : $("#hidRest3_<%=xIdx%>").val()
         ,hidTanFull1_<%=xIdx%>     : $("#hidTanFull1_<%=xIdx%>").val()
         ,hidTanFull2_<%=xIdx%>     : $("#hidTanFull2_<%=xIdx%>").val()
         ,hidTanFull3_<%=xIdx%>     : $("#hidTanFull3_<%=xIdx%>").val()
         ,hidTanFull4_<%=xIdx%>     : $("#hidTanFull4_<%=xIdx%>").val()
         ,hidRestFull1_<%=xIdx%>    : $("#hidRestFull1_<%=xIdx%>").val()
         ,hidRestFull2_<%=xIdx%>    : $("#hidRestFull2_<%=xIdx%>").val()
         ,hidRestFull3_<%=xIdx%>    : $("#hidRestFull3_<%=xIdx%>").val()
         ,txtKinmKbn<%=xIdx%>       : $("#txtKinmKbn<%=xIdx%>").val()
         ,txtTaikin<%=xIdx%>        : $("#txtTaikin<%=xIdx%>").val()
         ,txtRest1S_<%=xIdx%>       : arrTxtRest1S[<%=xIdx%>]
         ,txtRest1E_<%=xIdx%>       : arrTxtRest1E[<%=xIdx%>]
         ,txtRest2S_<%=xIdx%>       : arrTxtRest2S[<%=xIdx%>]
         ,txtRest2E_<%=xIdx%>       : arrTxtRest2E[<%=xIdx%>]
         ,txtRest3S_<%=xIdx%>       : arrTxtRest3S[<%=xIdx%>]
         ,txtRest3E_<%=xIdx%>       : arrTxtRest3E[<%=xIdx%>]
         ,idTanka1_<%=xIdx%>        : $("#idTanka1").val()
         ,idTanka2_<%=xIdx%>        : $("#idTanka2").val()
         ,idTanka3_<%=xIdx%>        : $("#idTanka3").val()
         ,idTanka4_<%=xIdx%>        : $("#idTanka4").val()
         ,idJitudo_<%=xIdx%>        : $("#idJitudo").val()
         ,hidDispKey<%=xIdx%>     : $("#hidDispKey<%=xIdx%>").val()
         ,hidWorkDate<%=xIdx%>      : $("#hidWorkDate<%=xIdx%>").val()
         ,txtCnt1_<%=xIdx%>         : $("#txtCnt1_<%=xIdx%>").val()
         ,txtCnt2_<%=xIdx%>         : $("#txtCnt2_<%=xIdx%>").val()
         ,txtCnt3_<%=xIdx%>         : $("#txtCnt3_<%=xIdx%>").val()
         <% Next %>
         }
         , function(text, status) {asjExecute_CallBack(text, status);}
      );
}

function asjExecute_CallBack(text, status)
{	
    //セッションチェック(/common_t/js_common.js内のcsSessionCheck_Ajax()と同じ)
	if (text != null && text != undefined) {
		if (text.indexOf("errormsg.asp?errorCd=0") >= 0) {
			top.window.location.href = "../../../food/common/errormsg.asp?errorCd=0";
			return false;
		}
	}

	if(status == "success")
	{
        switch ($("#idAjaxCallBack").val()) {
        case "1":
            afOnloadJava(1);
            asjReCalc();
            break;
        case "2":
            parent.fraCommand.asWinClose();
            frmCommand.submit();
            parent.fraSearch.idSyainNm.innerText = $("#idAjaxSyainNm").val();
            break;
        }
	} else if (status == "timeout") {
		// タイムアウト
		alert("非同期通信に失敗しました。");
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました。");
	}
	//検索中POPUP閉じる
	//parent.fraCommand.asWinClose();
}

//値が空の場合、スペースを設定
function afSetSpace(value)
{
	if(value != "")
	{
		return value;
	} else {
		return " ";
	}
}

// シフト反映後、再計算
function asjReCalc()
{
	var xIdx;
	var xRow;
	xRow = parseInt("<%=agintCnt%>");

	for(xIdx = 0; xIdx<xRow;xIdx++)
	{
	afSaikeisan(xIdx);
	if(xRow!=1)
	{
		idTanka1[xIdx].innerText = afFmtData(String(frmUpdate.hidTan1[xIdx].value),2);
		idTanka2[xIdx].innerText = afFmtData(String(frmUpdate.hidTan2[xIdx].value),2);
		idTanka3[xIdx].innerText = afFmtData(String(frmUpdate.hidTan3[xIdx].value),2);
		idTanka4[xIdx].innerText = afFmtData(String(frmUpdate.hidTan4[xIdx].value),2);
		idJitudo[xIdx].innerText = afFmtData(String(frmUpdate.hidWork[xIdx].value),2);
	} else {
		idTanka1.innerText = afFmtData(String(frmUpdate.hidTan1.value),2);
		idTanka2.innerText = afFmtData(String(frmUpdate.hidTan2.value),2);
		idTanka3.innerText = afFmtData(String(frmUpdate.hidTan3.value),2);
		idTanka4.innerText = afFmtData(String(frmUpdate.hidTan4.value),2);
		idJitudo.innerText = afFmtData(String(frmUpdate.hidWork.value),2);
		}
	}
}
//-->
</script>

<%
end sub
%>
