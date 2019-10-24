 <%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : command.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/05/07 Ver 001 ?A???d001?A?・?e  by ?c??
'*  更新履歴　: 2007/03/09 Ver 7.3.8 項目「客数」の追加 by 飯塚
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
	
var xdaynaw=<%= DatePart("yyyy",now) & Right("00" & DatePart("m",now),2) & Right("00" & DatePart("d",now),2)%>;

<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>
function KoushinChkdate(xObject)
{	//更新時入力チェック--------2001/10/29追加  宮城
	var xLen;
	var xMozi;
	var xv;
	
	if (xObject.value == ''){xObject.value = 0;}
	if (csFuncToHankaku(xObject)==false){return false;}
	xLen = xObject.value.lastIndexOf(",",xObject.value.length);
	if ((xLen>0)==true){
		xv = xObject.value.split(",");
		xMozi = xv[0];
		for (var i=1; i < xv.length; i++){
			xMozi = xMozi + xv[i];}
		xObject.value = xMozi;
						}
	if (csFuncIsNumeric2(xObject,7,0)==false){return false;}		
	if (afPluschk(xObject)==false){return false;}
	xObject.value = afCanma(xObject.value)
	return true;
}


//検索ボタン押下時データ処理
function afKensaku_Chk()
{
	if (afNowDayChk()==false){return false};
	if (afNewTankaChk()==false){return false};
	//if (afSend_Value()==false){return false};
	return true;
}
//更新ボタン押下時データ処理
function afKoushin_Chk()
{
	//2001/10/29 miyagi-------------------------str
	var apintidx = 0;
	
	if (parent.fraMeisai.document.frmMeisai.hidGyoCnt.value!="1"){
		while (apintidx<eval(parent.fraMeisai.document.frmMeisai.hidGyoCnt.value))
		{
			if (KoushinChkdate(parent.fraMeisai.document.frmMeisai.txtKumisuu(apintidx))==false){return false;break;};
			if (KoushinChkdate(parent.fraMeisai.document.frmMeisai.txtKyakusuu(apintidx))==false){return false;break;};
			
			apintidx++;
		}}
	else{
			if (KoushinChkdate(parent.fraMeisai.document.frmMeisai.txtKumisuu)==false){return false;};
			if (KoushinChkdate(parent.fraMeisai.document.frmMeisai.txtKyakusuu)==false){return false;};
	}
	//------------------------------------------end
	
	if (afSend_Meisai()==false){return false};
	//if (afNowDayChk()==false){return false};
	return true;
}
//売上日日妥当チェック
function afNewTankaChk()
{
	<% csChkDate "parent.fraList.document.frmSearch.Uri_Year", _
			     "parent.fraList.document.frmSearch.Uri_Month", _
			     "parent.fraList.document.frmSearch.Uri_Day" %>		     
	return true;
}
//検索画面の値を取得
function afSend_Value()
{
	//引継企業CDの値を取得
	//document.frmKensaku.hidKigyoCd.value=parent.fraList.document.frmSearch.hidKigyoCd.value;
	//店舗CDの値を取得
	//document.frmKensaku.hidtenCd.value=parent.fraList.document.frmSearch.seltenList.value;
	//売上日の値を取得
	//document.frmKensaku.hidYear.value=parent.fraList.document.frmSearch.Uri_Year.value;
    //document.frmKensaku.hidMonth.value=parent.fraList.document.frmSearch.Uri_Month.value;
    //document.frmKensaku.hidDay.value=parent.fraList.document.frmSearch.Uri_Day.value;
	return true;
}
//明細画面の値を取得&データチェック
function afSend_Meisai()
{
	var apintIdx;
	//企業CDの値を取得
	document.frmKoushin.hidKigyoCd.value=parent.fraList.document.frmSearch.hidKigyoCd.value;
	//店舗CDの値を取得
	document.frmKoushin.hidtenCd.value=parent.fraList.document.frmSearch.seltenList.value;
	//売上日の値を取得
	document.frmKoushin.hidstart.value=parent.fraMeisai.document.frmMeisai.hidstart.value;
    document.frmKoushin.nextjyoken.value=parent.fraMeisai.document.frmMeisai.nextjyoken.value;
    //document.frmKoushin.hidDay.value=parent.fraList.document.frmSearch.Uri_Day.value;
    document.frmKoushin.hidData.value=parent.fraMeisai.document.frmMeisai.hidNewTankaDate.value;
    document.frmKoushin.hidGyoCnt.value=parent.fraMeisai.document.frmMeisai.hidGyoCnt.value;
		apintIdx=0;
		if (parent.fraMeisai.document.frmMeisai.hidGyoCnt.value!="1"){
		while (apintIdx<parent.fraMeisai.document.frmMeisai.hidGyoCnt.value)
		{
			//客層CDの値を取得
			parent.fraCommand.document.frmKoushin.hidKyakusouCd(apintIdx).value=parent.fraMeisai.hidKyakusou(apintIdx).innerHTML;
			//組数の値を取得
			parent.fraCommand.document.frmKoushin.txtKumisuu(apintIdx).value=parent.fraMeisai.document.frmMeisai.txtKumisuu(apintIdx).value;
			//客数の値を取得
			parent.fraCommand.document.frmKoushin.txtKyakusuu(apintIdx).value=parent.fraMeisai.document.frmMeisai.txtKyakusuu(apintIdx).value;
		
		apintIdx=apintIdx+1;
		}}
		else{
			//客層CDの値を取得
			parent.fraCommand.document.frmKoushin.hidKyakusouCd(apintIdx).value=parent.fraMeisai.hidKyakusou.innerHTML;
			//組数の値を取得
			parent.fraCommand.document.frmKoushin.txtKumisuu(apintIdx).value=parent.fraMeisai.document.frmMeisai.txtKumisuu.value;
			//客数の値を取得
			parent.fraCommand.document.frmKoushin.txtKyakusuu(apintIdx).value=parent.fraMeisai.document.frmMeisai.txtKyakusuu.value;
		}
	return true;
}
//数値チェック
function afChkNumber(apCtlNm,aglngKeta,aglngKeta1,aglngKeta2)
{
	csFuncToHankaku(apCtlNm);															//全角⇒半角
	if (aglngKeta1 == 0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};								//数値チェック
	}else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};						//桁数チェック
	
}
//-------------------------------2001/10/29 miyagi   start ---
//////////////////////
function afCanma(xNum)
//////////////////////
	/* カンマ編集を行う */
	{	
	var xNumeric;
	var v_point;
	var v_result = "";
	var v_offset = 0;
	
	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);

	
	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
		
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
	}
//////////////////////////
function afPluschk(xObject)
//////////////////////////
	/* マイナス入力チェック*/
	//メッセージ表示・セットフォーカス
	{
	var xVal = xObject.value;
	if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
	}
//---------------------------------------------------  end  ---
//売上日日妥当チェック
function afNowDayChk()
{
		var xGen;
		var xdaysyu= parent.fraList.document.frmSearch.Taisyo_From.value;
		
		xGen=parent.fraList.document.frmSearch.Uri_Year.value + parent.fraList.document.frmSearch.Uri_Month.value + parent.fraList.document.frmSearch.Uri_Day.value;
		if (Number(xdaynaw)<Number(xGen)){
			alert("今日以降のデータを入れる事はできません。");
			return false};
		//if (Number(xdaysyu)>Number(xGen)){
		//	alert("前々月以前は入力できません");
		//	return false};
	return true;
}	

//コマンドボタン動作処理
function kensakuimg1()
{
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function kensakuimg2()
{
document.kensakuimg.src="../images/kensakukaishi.gif";
}
function koushinimg1()
{
document.koushinimg.src="../images/koushin_on.gif";
}
function koushinimg2()
{
document.koushinimg.src="../images/koushin.gif";
}
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}
function imgMenu3()
{
document.imgUrinyu.src="../images/modoru_on.gif";
}
function imgMenu4()
{
document.imgUrinyu.src="../images/modoru.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "売上客層別入力" %>
	return true;
}
-->
</script>
</head>

<body>
	<!--コマンドボタン-->
	<table width="100%" align="center" height="100%" border="0" cellspacing="0" cellpadding="0">
	<tr align="center"><td>
		<table width="110px" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<% 'ins-sta 2001/11/30 by にしむら %>
				<!--<td nowrap align="center"><a href="command.asp?hidstart=<%=Request("hidstart")%>&hidCommandPhase=<%=Request("hidCommandPhase")%>&nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">-->				
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<% 'ins-end 2001/11/30 %>
				<img src="../images/kensakukaishi.gif" name="kensakuimg" alt="検索" onclick="parent.fraList.asWindowChk();if(afKensaku_Chk()){parent.fraList.frmSearch.submit();}" border="0" width="90" height="18"></td></a>
			</tr>
			<tr>
			<%if Request("hidCommandPhase")=1 then%>
				<!--更新ボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
				<img src="../images/koushin.gif" name="koushinimg" alt="更新"
					onclick="parent.fraList.asWindowChk();if(afKoushin_Chk()){frmKoushin.submit();}" border="0" width="90" height="18"></td></a>	
			<%else%>
				<!--更新ボタン(使用不可)-->
				<td nowrap align="center">
				<img src="../images/koushin_disable.gif" name="koushinimg" alt="更新不可" border="0" width="90" height="18"></td></a>
			<%end if%>
			</tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr>
				<%if Request("hidstart")="0" then%>
				<td align="center" NOWRAP>
					<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
						<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
							onclick="if(afAskEnd()){frmMenu.submit();}" 
							border="0" WIDTH="90" HEIGHT="18"></td></a>
				<%else%>
				<td align="center" NOWRAP>
					<a href="#" target="_self" onMouseOver="imgMenu3()" onMouseOut="imgMenu4()">
						<img SRC="../images/modoru.gif" name="imgUrinyu" alt="売上入力に戻る" 
							onclick="if(afAskEnd()){frmUrinyu.submit();}" 
							border="0" WIDTH="90" HEIGHT="18"></td></a>
				<%end if%>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img src="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
			</tr>
		</table>
	</td></tr>
	</table>

<!--更新ボタン押下時にvalueを設定→START-->
<form action="meisai.asp" method="POST" name="frmKoushin" target="fraMeisai">
	<input type="hidden" name="hidKigyoCd">
    <input type="hidden" name="hidtenCd">
    <input type="hidden" name="hidData">
    <!--<input type="hidden" name="hidMonth">
    <input type="hidden" name="hidDay">-->
	<input type="hidden" name="hidKensakuHoukou" value="0">	<!--検索方向(0：初期表示)-->
	<input type="hidden" name="hidRcdNumber" value="0">		<!--表示先頭位置-->
	<input type="hidden" name="hidKoushinFlg" value="1">	<!--更新フラグ-->
	<input type="hidden" name="hidMode" value="1">			<!--検索モード-->
    <input type="hidden" name="hidGyoCnt">					<!--表示明細行数-->
    <input type="hidden" name="hidstr" value="1">
    <input type="hidden" name="hidstart" >
    <input type="hidden" name="nextjyoken">
<%
	
	Dim apintIdx		' ループカウンタ
	for apintIdx=0 to 99
%>
		<input type="hidden" name="txtKumisuu">
		<input type="hidden" name="txtKyakusuu">
		<input type="hidden" name="hidKyakusouCd">
		<!--<input type="hidden" name="txtHonbuTanKa">
		<input type="hidden" name="txtTenpoTanKa">
		<input type="hidden" name="hidHonbuUpFlg" value="0"><!--本部売価更新フラグ-->		
		<!--<input type="hidden" name="hidTenpoUpFlg" value="0"><!--店舗売価更新フラグ-->				
<%			
	next
%>

</form>
<!--更新ボタン押下時にvalueを設定→END-->

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
</form>
<form action="../gaf100/default.asp?hidstr=1&nextjyoken=<%=request("nextjyoken")%>" method="POST" name="frmUrinyu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
