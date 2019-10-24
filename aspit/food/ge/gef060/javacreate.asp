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

function ajCheckKey()
{
	switch (event.keyCode){
	case 37:
		afScrollCtl('h',-1);
		break;
	case 38:
		afScrollCtl('v',-1);
		break;
	case 39:
		afScrollCtl('h',1);
		break;
	case 40:
		afScrollCtl('v',1);
		break;
	default:
		break;
	}
}

//ドラッグ＆ドロップ
function afCheckMouse(xRow,xCol)
{
var xCnt;
var xColIdx;
var xMaxCol;

	if (xRow==frmTime.hidRow.value){
		if (xCol<frmTime.hidCol.value){
			xMaxCol = frmTime.hidCol.value;
			xCnt = xCol;}
		else{
			xMaxCol = xCol;
			xCnt = frmTime.hidCol.value;}
		xCnt = xCnt - 1;
		do {
			xCnt++;
			if (xCnt>95) {break;}
			afChangeColor(xRow,xCnt);}
		while (xCnt != xMaxCol)
		afKeisanRoudou(xRow,'idTime' + xRow);}
	frmTime.hidCol.value=-1;
	frmTime.hidRow.value=-1;
	for(xColIdx=0;xColIdx<=95;xColIdx++){
		if (xColIdx>95){break;}
//		if (document.all("hidcel"+xRow,xColIdx).value!=''){break}
		if (document.all("hidcel"+xRow,xColIdx).value=='1'){break}
	}

	if (xColIdx>95){
		if (document.all("hidKinKbn"+xRow).value!='3' && document.all("hidKinKbn"+xRow).value!='4'){
			document.all("hidKinKbn"+xRow).checked=false;}}
	else{
		if (document.all("hidKinKbn"+xRow).value!='1'){
			document.all("hidKinKbn"+xRow).checked=true;}}
	afKinmuKbn(xRow);
}

//シフト配置
function afChangeColor(xRow,xCol)
{
	switch (document.all("hidcel"+xRow,xCol).value){
	case "1" :
		document.all("cel"+xRow,xCol).style.backgroundColor='<% = COLOR_NULL %>';
		document.all("hidcel"+xRow,xCol).value='';
		break;
	case "" :
		document.all("cel"+xRow,xCol).style.backgroundColor='<%=COLOR_SHIFT%>';
		document.all("hidcel"+xRow,xCol).value='1';
		break;
	default :
		break;
	}
}

//画面スクロール設定
function afScrollCtl(xType,xCnt){
var amount;
	if (xType=="v"){
		amount = 34 * xCnt
		doScrollerIE('LayMeisai',amount,xType);
		doScrollerIE('LayName',amount,xType);}
	else{
		amount = 40 * xCnt
		doScrollerIE('LayMeisai',amount,xType);
		doScrollerIE('LayHed',amount,xType);}
}
//画面スクロール
function doScrollerIE(src,amount,xType) {
	if (xType=="v"){
		document.all[src].scrollTop+=amount}
	else{
		document.all[src].scrollLeft+=amount}
}

//勤務区分ｾｯﾄ
function afKinmuKbn(xRow)
{
	if (document.all("hidKinKbn"+xRow).checked==false){
		for(xCol=0;xCol<=95;xCol++){
			if (document.all("hidcel"+xRow,xCol).value=='1'){
				document.all("cel"+xRow,xCol).style.backgroundColor='<% = COLOR_NULL %>';
				document.all("hidcel"+xRow,xCol).value='';}
		document.all("hidKinKbn"+xRow).value='';}
		document.all("idTime"+xRow).innerText='　';
	}		
	else{
		document.all("hidKinKbn"+xRow).value='0';}
}

//勤務時間自動セット
function afAutoKinmSet(xRow)
{
	if (document.all("hidKinKbn"+xRow).checked==true){
		for(xCol=0;xCol<=95;xCol++){
			if (document.all("hidYoteiCel"+xRow,xCol).value=='1' && document.all("hidcel"+xRow,xCol).value==''){
				document.all("cel"+xRow,xCol).style.backgroundColor='<% = COLOR_SHIFT %>';
				document.all("hidcel"+xRow,xCol).value='1';}
		}
		afKeisanRoudou(xRow,'idTime'+xRow);
	}
}

//労働時間計算
function afKeisanRoudou(xRow,ctlId)
{
var xCol;
var xCnt;
	xCnt=0;
	for(xCol=0;xCol<=95;xCol++){
		if (document.all("hidcel"+xRow,xCol).value=='1' || (document.all("hidcel"+xRow,xCol).value=='2' && '<%=aglngSelBusyoCd%>'=='NOSELECT')){		
			xCnt++;}
	}
	document.all(ctlId).innerText=afFmtData(String(xCnt/4),2);
}

function afFmtData(xValue,xKeta)
{
	if (xValue==0){
		return " ";}
	else{
		return cfFmtPoint(xValue,xKeta);}
}

//出勤人数計算(時間単位)
function afKeisanNinzu(xFlg , xKbn)
{
var xRow;
var xCol;
var xCnt;
var xIdx;
var xIdCol;
var xRowCnt;

	if (xKbn != 0){
		parent.fraCommand.asDisable(1);
		parent.fraTitle.ShowWaitWindow(1);
	}
	addRow= new Array;
	xRowCnt=0;
	for(xRow=0;xRow<=<%=cfArrayCount(agstrShiftData,2) / 2 - 1%>;xRow++){
		if (document.all("hidKinKbn"+xRow).value =='0' || document.all("hidKinKbn"+xRow).value =='1'){
			xRowCnt++;
			addRow[xRowCnt-1]=xRow;}}

	xIdCol = 0;
	xCnt=0;
	for(xCol=0;xCol<95;xCol++){
		for(xIdx=0;xIdx<=4/xFlg-1;xIdx++){
			for(xRow=0;xRow<=xRowCnt-1;xRow++){
				if (document.all("hidcel"+addRow[xRow],xCol+xIdx).value=='1' || (document.all("hidcel"+addRow[xRow],xCol+xIdx).value=='2' && '<%=aglngSelBusyoCd%>'=='NOSELECT')){
					xCnt++;}
			}}
		xCol=xCol+xIdx-1;
		
		if((xCol%4)==3){
			if (xFlg!=1){
				xCnt=Math.round((xCnt+0.49)/4*xFlg)/2
				if (Number(document.all("hidHituyouNinzu"+xIdCol).value)>Number(xCnt)){
					document.all("idHNinzu"+xIdCol).color='red';
					document.all("idNinzu"+xIdCol).color='red';}
				else{
					document.all("idHNinzu"+xIdCol).color='black';
					document.all("idNinzu"+xIdCol).color='black';}}
			else{
				xCnt=Math.round((xCnt+0.49)/4*xFlg)}

			if (xCnt>0){
				document.all("idNinzu"+xIdCol).innerText=xCnt;}
			else{
				document.all("idNinzu"+xIdCol).innerText='　';}
			xIdCol++;
			xCnt=0;
		}
	}

	xIdCol = 0;
	xCnt = 0;
	if(xFlg==1){
		for(xRow=0;xRow<=xRowCnt-1;xRow++){
			if(document.all("idTime"+addRow[xRow]).innerText>0){
				xIdCol = Number(xIdCol) + Number(document.all("idTime"+addRow[xRow]).innerText);
				xCnt++;
			}
			idNisu.innerText = xCnt + '日';
//			idRoudouKei.innerText = afFmtData(String(xIdCol),2);
		}
		if (xRowCnt == 0){
			idNisu.innerText = 0 + '日';
		}
	}
	
//	parent.fraTitle.asWinClose();
//	parent.fraCommand.asDisable(1);

	if (xKbn != 0){
		//更新処理
		if (document.frmTime.hidPhase.value != 3){
			document.frmTime.hidPhase.value = 1;
		}
		afUpdate(1);
	}
}


//データ更新チェック
//vFlg:再計算の場合
function afUpdate(vFlg)
{
var xRow;
var xCol;
var xCnt;

	//従業員追加ﾎﾟｯﾌﾟｱｯﾌﾟClose
	if (document.frmTime.hidPhase.value != 3){
		parent.fraSearch.asCloseSyainWindow();
	}

/*  更新しますのメッセージはチェック後に Rev 11.10.4
	if (vFlg != 1){
		if(! confirm("更新します。よろしいですか？")) {
			parent.fraCommand.asDisable(1);
			return true;
		}
		parent.fraTitle.ShowWaitWindow(2);
	}
*/

	for(xRow=0;xRow<=<%=cfArrayCount(agstrShiftData,2) / 2 - 1%>;xRow++){
		if (document.all("hidKinKbn"+xRow).value !='0' && document.all("hidKinKbn"+xRow).value !='1' 
		    && document.all("hidKinKbn"+xRow).value !='3' && document.all("hidKinKbn"+xRow).value !='4'
		    && document.all("hidKinKbn"+xRow).value !=' ' && document.all("hidKinKbn"+xRow).value !=''){
			parent.fraTitle.asWinClose();
			parent.fraCommand.asDisable(1);
		    alert("勤務区分が正しくありません");
			document.all("hidKinKbn"+xRow).focus();
			return;
		}

		if (document.all("hidOuen"+xRow).disabled==false && document.all("hidKinKbn"+xRow).value>="2" && document.all("hidOuen"+xRow).value=='1'){
			parent.fraTitle.asWinClose();
			parent.fraCommand.asDisable(1);
			alert("勤務区分は休みにすることはできません");
			document.all("hidKinKbn"+xRow).focus();
			return;
		}
		for(xCol=0;xCol<=95;xCol++){
			if (xCol>95){break;}
//			if (document.all("hidcel"+xRow,xCol).value!=''){break}
			if (document.all("hidcel"+xRow,xCol).value=='1'){break}
		}
		if (xCol>95){
			if (document.all("hidKinKbn"+xRow).value =='1' || document.all("hidKinKbn"+xRow).value=='0'){
				parent.fraTitle.asWinClose();
				parent.fraCommand.asDisable(1);
				alert("出勤データがありません");
				document.all("hidKinKbn"+xRow).focus();
				return;
			}
		} else {
			if (document.all("hidKinKbn"+xRow).value =='3' || document.all("hidKinKbn"+xRow).value=='4'){
				parent.fraTitle.asWinClose();
				parent.fraCommand.asDisable(1);
				alert("勤務区分は休みにすることはできません");
				document.all("hidKinKbn"+xRow).focus();
				return;
			}
		}
	}
	parent.fraTitle.asWinClose();
//	if (confirm("更新します、よろしいですか？")){

	if (vFlg != 1){
		if(! confirm("更新します。よろしいですか？")) {
			parent.fraCommand.asDisable(1);
			return true;
		}
		parent.fraTitle.ShowWaitWindow(2);
	}

	frmTime.submit();
	return true;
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

//ﾁｪｯｸﾎﾞｯｸｽと労働時間の再ｾｯﾄ処理
function asSetCheckAndWorkTime(vMaxRow){

var xCol
var xRow
var jFlg

	for (xRow=0; xRow<=vMaxRow; xRow++){
		//ﾌﾗｸﾞの初期化
		jFlg = false;
		for (xCol=0;xCol<=95;xCol++){
			if (document.all("hidcel"+xRow,xCol).value=='1'){
				//ﾌﾗｸﾞを立てる
				jFlg = true;
			}
		}
		if (jFlg==true){
			//ﾁｪｯｸﾎﾞｯｸｽにﾁｪｯｸをつける
			document.all("hidKinKbn"+xRow).value   = '0';
			document.all("hidKinKbn"+xRow).checked = true;
			//労働時間を取得
			afKeisanRoudou(xRow,'idTime'+xRow);
		} else {
			//ﾁｪｯｸﾎﾞｯｸｽからﾁｪｯｸをはずす
			document.all("hidKinKbn"+xRow).value   = '';
			document.all("hidKinKbn"+xRow).checked = false;
			//労働時間のｸﾘｱ
			document.all("idTime"+xRow).innerText  = '　'
		}
	}
}

//-->
</script>

<%	call cfFmtPoint%>

<%
end sub
%>
