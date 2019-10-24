<%
sub asCreateJava()
%>
<script language="JavaScript">
<!--
//検索部の社員名を表示
function afDispSyainNm()
{
	parent.fraSearch.idSyainNm.innerText = "<%=agstrSyainNm%>";
}

//シフト配置

function afChangeColor(xRow,xColFrom,xColTo,xDisp)
{
var xCol;
var xCnt;
var xTime;
var xMyTime;
	
	xCnt=0;
	for(xCol=xColFrom;xCol<=xColTo;xCol++){
		if (document.all("hidcel"+xRow,xCol).value==1){
			xCnt--;
			document.all("hidcel"+xRow,xCol).value='';
			if (xCol>=xDisp*4 && xCol<=xDisp*4+47){
				document.all("cel"+xRow,xCol-xDisp*4).style.backgroundColor='<% = COLOR_NULL %>';}
			}
		else{
			if (document.all("hidcel"+xRow,xCol).value==''){
				xCnt++;
				document.all("hidcel"+xRow,xCol).value='1';
				if (xCol>=xDisp*4 && xCol<=xDisp*4+47){
					document.all("cel"+xRow,xCol-xDisp*4).style.backgroundColor='<% = COLOR_SHIFT %>';}
				}}
	}
	if (document.all("hidTime"+xRow).value=='　' || document.all("hidTime"+xRow).value==''){
		xTime=afFmtData(String(xCnt/4),2);}
	else{
		xTime=afFmtData(String(Number(document.all("hidTime"+xRow).value)+xCnt/4),2);}
		
	if (xTime=='　' || xTime==' ' || xTime==''){
		xMyTime=0;}
	else{
		xMyTime=xTime;}
	afTimeSet(xRow,xTime,xMyTime);
	
}

function afTimeSet(xRow,xTime,xMyTime)
{
	
	document.all("hidTime"+xRow).value=xTime;
	document.all("idTime"+xRow).innerText=xTime;
	if (xMyTime==0){
		document.all("hidKinKbn"+xRow).checked=false;
		document.all("hidKinKbn"+xRow).value='';}
	else{
		document.all("hidKinKbn"+xRow).checked=true;
		document.all("hidKinKbn"+xRow).value='0';}

}
//勤務区分ｾｯﾄ
function afKinmuKbn(xRow,xDisp)
{
var xCol;
var xCnt;
var xMyCnt;
var xTime;
var xMyTime;

	xCnt=0;
	xMyCnt=0;
	parent.fraTitle.ShowWaitWindow(1);
	for(xCol=0;xCol<=95;xCol++){
		if (document.all("hidcel"+xRow,xCol).value=='1' && document.all("hidKinKbn"+xRow).checked==false){
			document.all("hidcel"+xRow,xCol).value='';
			if (xCol>=xDisp*4 && xCol<=xDisp*4+47){
				document.all("cel"+xRow,xCol-xDisp*4).style.backgroundColor='<% = COLOR_NULL %>';}
			}
		else{
			if (document.all("hidcel"+xRow,xCol).value==2 && frmTime.selBusyo.value=='NOSELECT'){
				xCnt++;}
			else{
				if (document.all("hidYoteicel"+xRow,xCol).value==1 && document.all("hidKinKbn"+xRow).checked==true && document.all("hidcel"+xRow,xCol).value==''){
					document.all("hidcel"+xRow,xCol).value=1;
					xCnt++;
					xMyCnt++;
					if (xCol>=xDisp*4 && xCol<=xDisp*4+47){
						document.all("cel"+xRow,xCol-xDisp*4).style.backgroundColor='<% = COLOR_SHIFT %>';}
					}}				
			}
	}
	xTime=afFmtData(String(xCnt/4),2);
	xMyTime=xMyCnt/4;
	
	afTimeSet(xRow,xTime,xMyTime);
	parent.fraTitle.asWinClose();
}

function afFmtData(xValue,xKeta)
{
	if (xValue==0){
		return " ";}
	else{
		return cfFmtPoint(xValue,xKeta);}
}

var subWin
function afOpenWindow()
{
	var url
	var option
	url = 'subwin.asp'

	option = 'width=140,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

var SyosaiWin;
//詳細ｳｲﾝﾄﾞｩ表示
function afOpenSyosaiWin(aplngRow,apstrDate,aplngSyainCd,apstrName,apstrKaishi,apintKensaku,apstrProc)
{
	var url
	var option

	url = 'syosai.asp?Row=' + aplngRow
	url = url + '&selDate=' + apstrDate + '&selCd=' + aplngSyainCd 	
	url = url + '&selName=' + apstrName + '&selKaishi=' + apstrKaishi
	url = url + '&intKensaku=' + apintKensaku + '&cgstrProc=' + apstrProc;

	option = 'width=300,height=200,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	SyosaiWin = window.open(url,'SyosaiWin',option)
}

//ｳｲﾝﾄﾞｳを閉じる(詳細ｳｲﾝﾄﾞｩ)
function asSyosaiWindowChk()
{
	if (SyosaiWin==null){
		return true;
	}
	if (SyosaiWin.closed){
		return true;
	}else{
		SyosaiWin.close();
	}
}

function afOpenWinSetTime(xRow,xTimeFrom,xTimeTo,xDisp)
{
	parent.fraTitle.ShowWaitWindow(1);
	parent.fraTitle.focus();
	afChangeColor(xRow,xTimeFrom,xTimeTo,xDisp);
	parent.fraTitle.asWinClose();
}
//表示切替
function afNextPage(xDisp,xMsg)
{
	//disabled制御
	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgKoushin.disabled=true;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	
	if (frmTime.radKensakuJyouken.value == 1){
		frmTime.button2.disabled=true;
	}
	if (frmTime.radKensakuJyouken.value == 2){
		frmTime.button1.disabled=true;
	}
	
	parent.fraTitle.ShowWaitWindow(xMsg);
	frmTime.action="meisai.asp"
	frmTime.hidKensaku.value=xDisp;
	frmTime.submit();
}

//更新
function afUpdate()
{
	if (confirm("更新します、よろしいですか？")){
		parent.fraTitle.ShowWaitWindow(3);
		frmTime.action="update.asp"
		frmTime.submit();}
}

//-->
</script>

<%	call cfFmtPoint%>

<%
end sub
%>