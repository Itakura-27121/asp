<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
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

function afCheck()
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
			  frmUpdate.txtRest3S<%=apstrJava%>.value!="" || frmUpdate.txtRest3E<%=apstrJava%>.value!=""))) {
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
	
	if (xFlg){
	if (confirm("エラーデータがありますが、更新してもよろしいですか？")){}
		else{return false;}}
	if (mFlg){
	if (confirm("日付跨ぎのデータがありますが、更新してもよろしいですか？")){}
		else{return false;}}
	if (confirm("更新してもよろしいですか？")){
		frmUpdate.submit();}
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

}

//HTML表示時起動Java
function afOnloadJava(apIdx)
{
var xIdx
var xCnt

	afSendSyainNm();
	if (Number(apIdx)==1){
		afCountSyukkin();
		afTimeKeisan();}

	for (xIdx=0;xIdx<<%=agintCnt%>;xIdx++){
		if (frmUpdate.txtKinmKbn<%=apstrJava%>.type=='text'){
			frmUpdate.txtKinmKbn<%=apstrJava%>.select();
			frmUpdate.txtKinmKbn<%=apstrJava%>.focus();
			frmCommand.hidCommandPhase.value=0;
			break;}}	
	frmCommand.submit();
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
		if (frmUpdate.hidOuenFlg<%=apstrJava%>.value==0){
			xCnt0=Number(xCnt0)+Number(frmUpdate.hidWork<%=apstrJava%>.value);}
		if (frmUpdate.hidOuenFlg<%=apstrJava%>.value==0){
			xCnt1=Number(xCnt1)+Number(frmUpdate.hidTan1<%=apstrJava%>.value);}
		if (frmUpdate.hidOuenFlg<%=apstrJava%>.value==0){
			xCnt2=Number(xCnt2)+Number(frmUpdate.hidTan2<%=apstrJava%>.value);}
		if (frmUpdate.hidOuenFlg<%=apstrJava%>.value==0){
			xCnt3=Number(xCnt3)+Number(frmUpdate.hidTan3<%=apstrJava%>.value);}
		if (frmUpdate.hidOuenFlg<%=apstrJava%>.value==0){
			xCnt4=Number(xCnt4)+Number(frmUpdate.hidTan4<%=apstrJava%>.value);}
	}
	idWork.innerText = cfFmtPoint(String(xCnt0),2);	//実働時間
	idTan1.innerText = cfFmtPoint(String(xCnt1),2);	//単価1時間
	idTan2.innerText = cfFmtPoint(String(xCnt2),2);	//単価2時間
	idTan3.innerText = cfFmtPoint(String(xCnt3),2);	//単価3時間
	idTan4.innerText = cfFmtPoint(String(xCnt4),2);	//単価4時間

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
		if (frmUpdate.txtKinmKbn<%=apstrJava%>.value<=1 && frmUpdate.txtKinmKbn<%=apstrJava%>.value!="" && frmUpdate.hidOuenFlg<%=apstrJava%>.value==0){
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

//ﾀｲﾑﾃｰﾌﾞﾙ宣言
var agIdx
var aryTimeTbl = new Array(95);
	for (agIdx=0;agIdx<96;agIdx++){
		aryTimeTbl[agIdx] = new Array(4)}
<%
    '単価時間設定(ﾀｲﾑﾃｰﾌﾞﾙ)
    For apintIdx = 3 To 0 Step -1
        If not(agstrTanTime(apintIdx) = "" or isnull(agstrTanTime(apintIdx))) Then
            If apintIdx = 3 Then
                apintIdx2 = 0
            Else
                apintIdx2 = apintIdx + 1
            End If
            xFromTime = agstrTanTime(apintIdx)
            If (agstrTanTime(apintIdx2) = "" or isnull(agstrTanTime(apintIdx2))) Then
                xToTime = agstrTanTime(0)
            Else
                xToTime = agstrTanTime(apintIdx2)
            End If
%>		afSetTbl("<%=xFromTime%>","<%=xToTime%>",0,<%=apintIdx+1%>);
<%            
        End If
    Next
%>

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
	afSetDisplay(xIdx);
}
//勤務時間再計算
function afSaikeisan(xIdx)
{
var xIndx1;
var xIndx2;
var xKinmTime;

	if (xIdx=="" || xIdx<0){return}

	if (afRestChk(xIdx)==false){afDefaultSet(xIdx);return}
	
	//初期化
	for (i=0;i<96;i++){
		for (xIndx2=1;xIndx2<5;xIndx2++){
			aryTimeTbl[i][xIndx2] = 0}
	}
	afSetTbl(frmUpdate.txtSyukkin<%=apstrJava%>.value,frmUpdate.txtTaikin<%=apstrJava%>.value,1,1);	//勤務時間
	afSetTbl(frmUpdate.txtRest1S<%=apstrJava%>.value,frmUpdate.txtRest1E<%=apstrJava%>.value,2,1);	//休憩1時間
	afSetTbl(frmUpdate.txtRest2S<%=apstrJava%>.value,frmUpdate.txtRest2E<%=apstrJava%>.value,3,1);	//休憩2時間
	afSetTbl(frmUpdate.txtRest3S<%=apstrJava%>.value,frmUpdate.txtRest3E<%=apstrJava%>.value,4,1);	//休憩3時間
	//データ妥当性チェック
	for (xIdx2=0;xIdx2<96;xIdx2++){
		if (Number(aryTimeTbl[xIdx2][1])==0 && (Number(aryTimeTbl[xIdx2][2])+Number(aryTimeTbl[xIdx2][3])+Number(aryTimeTbl[xIdx2][4])>=1)){
			afDefaultSet(xIdx);return;}
		if (Number(aryTimeTbl[xIdx2][2])+Number(aryTimeTbl[xIdx2][3])+Number(aryTimeTbl[xIdx2][4])>1){
			afDefaultSet(xIdx);return;}}
	//時間計算
	frmUpdate.hidRest1<%=apstrJava%>.value = afKeisan(2);
	frmUpdate.hidRest2<%=apstrJava%>.value = afKeisan(3);
	frmUpdate.hidRest3<%=apstrJava%>.value = afKeisan(4);
	frmUpdate.hidWork<%=apstrJava%>.value = afKeisan(1)- Number((Number(frmUpdate.hidRest1<%=apstrJava%>.value) 
											+ Number(frmUpdate.hidRest2<%=apstrJava%>.value) 
											+ Number(frmUpdate.hidRest3<%=apstrJava%>.value)));
	//単価時間計算
	frmUpdate.hidTan1<%=apstrJava%>.value=0;
	frmUpdate.hidTan2<%=apstrJava%>.value=0;
	frmUpdate.hidTan3<%=apstrJava%>.value=0;
	frmUpdate.hidTan4<%=apstrJava%>.value=0;
	for(xIndx1=0;xIndx1<96;xIndx1++){
		if (aryTimeTbl[xIndx1][1]==1 && aryTimeTbl[xIndx1][2]==0 && aryTimeTbl[xIndx1][3]==0 && aryTimeTbl[xIndx1][4]==0){
			switch (aryTimeTbl[xIndx1][0]){
			case 2:
				frmUpdate.hidTan2<%=apstrJava%>.value=Number(frmUpdate.hidTan2<%=apstrJava%>.value) + 0.25;
				break;
			case 3:
				frmUpdate.hidTan3<%=apstrJava%>.value=Number(frmUpdate.hidTan3<%=apstrJava%>.value) + 0.25;
				break;
			case 4:
				frmUpdate.hidTan4<%=apstrJava%>.value=Number(frmUpdate.hidTan4<%=apstrJava%>.value) + 0.25;
				break;
			default:
				frmUpdate.hidTan1<%=apstrJava%>.value=Number(frmUpdate.hidTan1<%=apstrJava%>.value) + 0.25;
			}}}
	afSetDisplay(xIdx);
}

function afSetDisplay(xIdx)
{
	idTanka1<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan1<%=apstrJava%>.value),2);
	idTanka2<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan2<%=apstrJava%>.value),2);
	idTanka3<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan3<%=apstrJava%>.value),2);
	idTanka4<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidTan4<%=apstrJava%>.value),2);
	idJitudo<%=apstrJava%>.innerText = afFmtData(String(frmUpdate.hidWork<%=apstrJava%>.value),2);
}

//ﾀｲﾑﾃｰﾌﾞﾙ設定
function afSetTbl(xTime1,xTime2,xIndx,xValue)
{
var sTime
var eTime
var stmpTime = xTime1.split(":");
var etmpTime = xTime2.split(":");
var i
	if (xTime1!="" && xTime2==""){
		xTime2 = "<%=agstrTanTime(0)%>";}
	if (xTime1!="" && xTime2!=""){
		sTime = Number(stmpTime[0]) + Number(stmpTime[1]) / 60;
		eTime = Number(etmpTime[0]) + Number(etmpTime[1]) / 60;
		i=sTime*4;
		do{
			aryTimeTbl[i][xIndx] = xValue;
			i++;
			if (i==96){i=0}}
		while (i!=eTime*4);
		}
}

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
				break;}}
	}
	xHour = "0" + String(xHour);
	xMin = "0" + String(xMin);
	xCtl.value = xHour.substr(xHour.length-2,2) + ":" + xMin.substr(xMin.length-2,2);
	return true;
}

//勤務時間計算
function afKeisan(xIndex)
{
var i;
var xTime;
	xTime=0;
	for (i=0;i<96;i++){
		xTime = Number(xTime) + Number(aryTimeTbl[i][xIndex]);
		}
	xTime = xTime / 4;
	return xTime;
}

//社員名称ｾｯﾄ
function afSendSyainNm()
{
	if (parent.fraSearch.frmSearch.txtSyainCd.value==""){
		parent.fraSearch.idSyainNm.innerText = "";}
	parent.fraSearch.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
}
//-->
</script>

<%
end sub
%>
