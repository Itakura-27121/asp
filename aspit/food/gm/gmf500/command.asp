<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/05/07 Ver 001 版数を001とする  by 田中
'*              : 2001/12/13 Ver 002 相場品区分によるエラーチェックの方法変更  by 宮城
'*              : 2005/08/08 Rev5.8.9 検索条件追加対応 by 安倍
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6&32 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script language="JavaScript">
<!--

<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>

//ブラウザの戻るボタンを無効化
	history.forward();

//検索ボタン押下時データ処理
function afKensaku_Chk()
{
	if (afNewTankaChk()==false){return false};
	if (afSend_Value()==false){return false};
	return true;
}
//更新ボタン押下時データ処理
function afKoushin_Chk()
{
	if (afSend_Meisai()==false){return false};
}	
//新単価開始日妥当チェック
function afNewTankaChk()
{
	<% csChkDate "parent.fraList.document.frmSearch.NewTanka_Year", _
			     "parent.fraList.document.frmSearch.NewTanka_Month", _
			     "parent.fraList.document.frmSearch.NewTanka_Day" %>		     

	document.kensakuimg.setAttribute("disabled", true);
	document.kensakuimg.src="../images/kensakukaishi_disable.gif";
	document.koushinimg.setAttribute("disabled", true);
	document.koushinimg.src="../images/koushin_disable.gif";
	return true;
}
//検索画面の値を取得
function afSend_Value()
{
	//引継企業CDの値を取得
	document.frmKensaku.hidKigyoCd.value=parent.fraList.document.frmSearch.hidKigyoCd.value;
	//表示件数の値を取得
	document.frmKensaku.hidKensu.value=parent.fraList.document.frmSearch.selHyoujiKensuList.value;
	//仕入先CDの値を取得
	document.frmKensaku.hidShiireCd.value=parent.fraList.document.frmSearch.selShiireList.value;
	//大分類CDの値を取得
	document.frmKensaku.hidDaibunruiCd.value=parent.fraList.document.frmSearch.selDaibunruiList.value;
	//新単価開始日の値を取得
	document.frmKensaku.hidYear.value=parent.fraList.document.frmSearch.NewTanka_Year.value;
    document.frmKensaku.hidMonth.value=parent.fraList.document.frmSearch.NewTanka_Month.value;
    document.frmKensaku.hidDay.value=parent.fraList.document.frmSearch.NewTanka_Day.value;
// add-sta 2005/08/08 by H.Abe Rev5.8.8
	// 食材コードの値を取得
	document.frmKensaku.txtSyokuzaiCodeFrom.value=parent.fraList.document.frmSearch.txtSyokuzaiCodeFrom.value;
	document.frmKensaku.txtSyokuzaiCodeTo.value=parent.fraList.document.frmSearch.txtSyokuzaiCodeTo.value;
	// 食材名称の値を取得
	document.frmKensaku.txtSyokuzaiName.value=parent.fraList.document.frmSearch.txtSyokuzaiName.value;
	// 単価適用区分の値を取得
	document.frmKensaku.hidTankaTekiyouKbn.value = parent.fraList.document.frmSearch.hidTankaTekiyouKbn.value;
// add-end 2005/08/08 by H.Abe Rev5.8.8
	return true;
}
//明細画面の値を取得&データチェック
function afSend_Meisai()
{
	var apintIdx;
	var apintKoushinFlg;
	var apstrSystemDate;
	var apstrNewTanka;
	
	apintIdx=0;
	apintKoushinFlg=0;
	
	if (parent.fraMeisai.document.frmMeisai.hidGyoCnt.value==1)
	{
		//業者CDの値を取得
		parent.fraCommand.document.frmKoushin.hidGyosyaCd[apintIdx].value=parent.fraMeisai.document.frmMeisai.hidGyosyaCd.value;
		//食材CDの値を取得
		parent.fraCommand.document.frmKoushin.hidSyokuzaiCd[apintIdx].value=parent.fraMeisai.document.frmMeisai.hidSyokuzaiCd.value;
		//本部売価の値を取得
		parent.fraCommand.document.frmKoushin.txtHonbuTanKa[apintIdx].value=parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value;
		//店舗売価の値を取得
		parent.fraCommand.document.frmKoushin.txtTenpoTanKa[apintIdx].value=parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value;
		//食材ID
			parent.fraCommand.document.frmKoushin.hidID[apintIdx].value = parent.fraMeisai.document.frmMeisai.hidID.value;

		if (((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value==""))
			|| ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value=="")))
				{alert("両方の売価を設定して下さい");
				return false;}
		//本部売価チェック
		if ((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value!=null))
		{
			if (afChkNumber(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa,8,2,11,parent.fraMeisai.frmMeisai.hidSoubaKbn,1)==false){return false};
			if (parseFloat(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value)!=parseFloat(parent.fraMeisai.document.frmMeisai.hidHonbuNewTanKa.value))
			{
				apintKoushinFlg=1;
				//本部売価更新フラグを「1」にセット
				parent.fraCommand.document.frmKoushin.hidHonbuUpFlg[apintIdx].value=1;
				parent.fraCommand.document.frmKoushin.hidTenpoUpFlg[apintIdx].value=1;
			}
		}
		//店舗売価チェック
		if ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value!=null))
		{
			if (afChkNumber(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa,8,2,11,parent.fraMeisai.frmMeisai.hidSoubaKbn,0)==false){return false};
			if (parseFloat(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value)!=parseFloat(parent.fraMeisai.document.frmMeisai.hidTenpoNewTanKa.value))
			{
				apintKoushinFlg=1;
				//店舗売価更新フラグを「1」にセット
				parent.fraCommand.document.frmKoushin.hidTenpoUpFlg[apintIdx].value=1;
				parent.fraCommand.document.frmKoushin.hidHonbuUpFlg[apintIdx].value=1;
			}
		}
		//if (parent.fraMeisai.document.frmMeisai.hidSoubaKbn.value!=0){
		//	if (Number(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value)!=Number(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value)){
		//		alert("相場品は(本部単価=店舗単価)を設定してください");
		//		parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.focus();
		//		return false;}
		//}
	}
	else
	{
		while (apintIdx<parent.fraMeisai.document.frmMeisai.hidGyoCnt.value)
		{
			//業者CDの値を取得
			parent.fraCommand.document.frmKoushin.hidGyosyaCd[apintIdx].value=parent.fraMeisai.document.frmMeisai.hidGyosyaCd[apintIdx].value;
			//食材CDの値を取得
			parent.fraCommand.document.frmKoushin.hidSyokuzaiCd[apintIdx].value=parent.fraMeisai.document.frmMeisai.hidSyokuzaiCd[apintIdx].value;
			//本部売価の値を取得
			parent.fraCommand.document.frmKoushin.txtHonbuTanKa[apintIdx].value=parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value;
			//店舗売価の値を取得
			parent.fraCommand.document.frmKoushin.txtTenpoTanKa[apintIdx].value=parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value;
			//食材ID
			parent.fraCommand.document.frmKoushin.hidID[apintIdx].value = parent.fraMeisai.document.frmMeisai.hidID[apintIdx].value;
			
			if (((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value==""))
				|| ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value=="")))
					{alert("両方の売価を設定して下さい");
					return false;}
			//本部売価チェック
			if ((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value!=null))
			{
				if (afChkNumber(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx],8,2,11,parent.fraMeisai.frmMeisai.hidSoubaKbn[apintIdx],1)==false){return false};
// add-sta 2005/08/09 by H.Abe Rev5.8.9
				// 単価適用区分が「固定金額」の場合
				if(parent.fraList.document.frmSearch.hidTankaTekiyouKbn.value == 2){
					if (parseFloat(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value) <= 0){
						alert("単価には0より大きい値を設定してください");
					}
				}
				else{
					if (parseFloat(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value) < 0){
						alert("単価には0以上の値を設定してください");
					}
				}
// add-end 2005/08/09 by H.Abe Rev5.8.9
				if (parseFloat(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value)!=parseFloat(parent.fraMeisai.document.frmMeisai.hidHonbuNewTanKa[apintIdx].value))
				{
					apintKoushinFlg=1;
					//本部売価更新フラグを「1」にセット
					parent.fraCommand.document.frmKoushin.hidHonbuUpFlg[apintIdx].value=1;
					//店舗売価更新フラグを「1」にセット
					parent.fraCommand.document.frmKoushin.hidTenpoUpFlg[apintIdx].value=1;
				}
			}
			//店舗売価チェック
			if ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value!=null))
			{
				if (afChkNumber(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx],8,2,11,parent.fraMeisai.frmMeisai.hidSoubaKbn[apintIdx],0)==false){return false};
// add-sta 2005/08/09 by H.Abe Rev5.8.9
				// 単価適用区分が「固定金額」の場合
				if(parent.fraList.document.frmSearch.hidTankaTekiyouKbn.value == 2){
					if (parseFloat(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value) <= 0){
						alert("単価には0より大きい値を設定してください");
					}

				}
				else{
					if (parseFloat(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value) < 0){
						alert("単価には0以上の値を設定してください");
					}
				}
// add-end 2005/08/09 by H.Abe Rev5.8.9
				if (parseFloat(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value)!=parseFloat(parent.fraMeisai.document.frmMeisai.hidTenpoNewTanKa[apintIdx].value))
				{
					apintKoushinFlg=1;
					//本部売価更新フラグを「1」にセット
					parent.fraCommand.document.frmKoushin.hidHonbuUpFlg[apintIdx].value=1;
					//店舗売価更新フラグを「1」にセット
					parent.fraCommand.document.frmKoushin.hidTenpoUpFlg[apintIdx].value=1;
				}
			}
			//if (parent.fraMeisai.document.frmMeisai.hidSoubaKbn[apintIdx].value!=0){
			//	if (Number(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value)!=Number(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value)){
			//		alert("相場品は(本部単価=店舗単価)を設定してください");
			//		parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].focus();
			//		return false;}
			//}
			apintIdx=apintIdx+1;
		}
	}
	
// add-sta 2005/08/08 by H.Abe Rev5.8.8
	// 単価適用区分の値を取得
	parent.fraCommand.document.frmKoushin.hidTankaTekiyouKbn.value = parent.fraList.document.frmSearch.hidTankaTekiyouKbn.value;
// add-end 2005/08/08 by H.Abe Rev5.8.8

	if (apintKoushinFlg==1){
		apstrRet = confirm("新単価開始日『" + parent.fraList.frmSearch.NewTanka_Year.value + "/" 
					+ parent.fraList.frmSearch.NewTanka_Month.value + "/"
					+ parent.fraList.frmSearch.NewTanka_Day.value + "』で更新します。" + "\r" + "よろしいですか？");
		if (apstrRet==true){
			if (afNewTankaChk()==false){return false};
			
			apstrNewTanka=parent.fraList.document.frmSearch.NewTanka_Year.value + "/" + parent.fraList.document.frmSearch.NewTanka_Month.value + "/" + parent.fraList.document.frmSearch.NewTanka_Day.value;
			apstrSystemDate=parent.fraMeisai.document.frmMeisai.hidSysDate.value;
			
			if (apstrSystemDate>apstrNewTanka){
				apstrRet=confirm("新単価開始日に過去日付が設定されています。" + "\r" + "よろしいですか？");
				if (apstrRet==false){return false};
			}
			//企業CDの値を取得
			parent.fraCommand.document.frmKoushin.hidKigyoCd.value=parent.fraMeisai.document.frmMeisai.hidKigyoCd.value;
			//表示件数の値を取得
			parent.fraCommand.document.frmKoushin.hidKensu.value=parent.fraMeisai.document.frmMeisai.hidKensu.value;
			//表示明細行数の値を取得
			parent.fraCommand.document.frmKoushin.hidGyoCnt.value=parent.fraMeisai.document.frmMeisai.hidGyoCnt.value;
			
			//新単価開始日の値を取得
			parent.fraCommand.document.frmKoushin.hidYear.value=parent.fraList.document.frmSearch.NewTanka_Year.value;
			parent.fraCommand.document.frmKoushin.hidMonth.value=parent.fraList.document.frmSearch.NewTanka_Month.value;
			parent.fraCommand.document.frmKoushin.hidDay.value=parent.fraList.document.frmSearch.NewTanka_Day.value;
			document.koushinimg.setAttribute("disabled", true);
			document.koushinimg.src="../images/koushin_disable.gif";
			parent.fraCommand.document.frmKoushin.submit();
			document.kensakuimg.setAttribute("disabled", true);
			document.kensakuimg.src="../images/kensakukaishi_disable.gif";
			document.koushinimg.setAttribute("disabled", true);
			document.koushinimg.src="../images/koushin_disable.gif";
		}
	}
	else{
		alert("変更後単価が設定されていません");
	}
	return true;
}
//数値チェック
function afChkNumber(apCtlNm,aglngKeta,aglngKeta1,aglngKeta2,apSouba,apKubun)
{
	csFuncToHankaku(apCtlNm);															//全角⇒半角
	if (aglngKeta1 == 0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};								//数値チェック
	}else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};						//桁数チェック
	if (apSouba.value!=2 && apCtlNm.value==0){
		alert("相場品(通常),通常品の食材は単価を設定してください");
		apCtlNm.focus();
		return false;}
	else{
		if (apSouba.value==2 && apCtlNm.value==0 && apKubun==0){
			alert("相場品の食材は店舗単価を設定してください");
			apCtlNm.focus();
			return false;}
		}
	
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function kensakuimg1(){
	if (afIsEnabled(document.kensakuimg)) {
		document.kensakuimg.src="../images/kensakukaishi_on.gif";
	}
}
function kensakuimg2(){
	if (afIsEnabled(document.kensakuimg)) {
		document.kensakuimg.src="../images/kensakukaishi.gif";
	}
}
function koushinimg1(){
	if (afIsEnabled(document.koushinimg)) {
		document.koushinimg.src="../images/koushin_on.gif";
	}
}
function koushinimg2(){
	if (afIsEnabled(document.koushinimg)) {
		document.koushinimg.src="../images/koushin.gif";
	}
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
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "企業食材単価マスタ" %>
	return true;
}
function asOnClickKensaku() {
    if (afIsEnabled(document.kensakuimg)) {
        if (afKensaku_Chk()) {
            kensakuimg.setAttribute("disabled", true);
            kensakuimg.src="../images/kensakukaishi_disable.gif";
            frmKensaku.submit();
        }
    }
}
function asOnClickKoushin() {
    if (afIsEnabled(document.koushinimg)) {
        afKoushin_Chk();
    }
}
-->
</script>
</head>

<body>
	<!--コマンドボタン-->
	<table  width="100%" align="center" height="100%" border="0" cellspacing="0" cellpadding="0">
	<tr align="center"><td>
	<table  width="110px" align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img src="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				onclick="asOnClickKensaku();" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		<%if Request("hidCommandPhase")=1 then%>
			<!--更新ボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
			<img src="../images/koushin.gif" name="koushinimg" alt="更新"
				onclick="asOnClickKoushin();" border="0" width="90" height="18"></td></a>	
		<%else%>
			<!--更新ボタン(使用不可)-->
			<td nowrap align="center">
			<img src="../images/koushin_disable.gif" name="koushinimg" alt="更新不可" border="0" width="90" height="18"></td></a>
		<%end if%>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img src="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
			onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img src="../images/top.gif" name="topimg" alt="topに戻る"  
			onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>

<!--検索ボタン押下時にvalueを設定→START-->
<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai">
	<input type="hidden" name="hidKigyoCd">
	<input type="hidden" name="hidKensu">
    <input type="hidden" name="hidShiireCd">
    <input type="hidden" name="hidDaibunruiCd">
    <input type="hidden" name="hidYear">
    <input type="hidden" name="hidMonth">
    <input type="hidden" name="hidDay">
	<input type="hidden" name="hidKensakuHoukou" value="0">	<!--検索方向(0：初期表示)-->
	<input type="hidden" name="hidRcdNumber" value="0">		<!--表示先頭位置-->
	<input type="hidden" name="hidKoushinFlg" value="0">	<!--更新フラグ-->
	<input type="hidden" name="hidMode" value="0">			<!--検索モード-->	
<!-- add-sta 2005/08/08 by H.Abe Rev5.8.8 -->
	<input type="hidden" name="txtSyokuzaiCodeFrom">
	<input type="hidden" name="txtSyokuzaiCodeTo">
	<input type="hidden" name="txtSyokuzaiName">
	<input type="hidden" name="hidTankaTekiyouKbn">
<!-- add-end 2005/08/08 by H.Abe Rev5.8.8 -->
</form>
<!--検索ボタン押下時にvalueを設定→END-->

<!--更新ボタン押下時にvalueを設定→START-->
<form action="meisai.asp" method="POST" name="frmKoushin" target="fraMeisai">
	<input type="hidden" name="hidKigyoCd">
	<input type="hidden" name="hidKensu">
    <input type="hidden" name="hidYear">
    <input type="hidden" name="hidMonth">
    <input type="hidden" name="hidDay">
	<input type="hidden" name="hidKensakuHoukou" value="0">	<!--検索方向(0：初期表示)-->
	<input type="hidden" name="hidRcdNumber" value="0">		<!--表示先頭位置-->
    <input type="hidden" name="hidGyoCnt">					<!--表示明細行数-->
	<input type="hidden" name="hidKoushinFlg" value="1">	<!--更新フラグ-->
	<input type="hidden" name="hidMode" value="1">			<!--検索モード-->
<!-- add-sta 2005/08/08 by H.Abe Rev5.8.8 -->
	<input type="hidden" name="hidTankaTekiyouKbn">
<!-- add-end 2005/08/08 by H.Abe Rev5.8.8 -->

<%
	Dim apintIdx		' ループカウンタ
	
	for apintIdx=0 to 25
%>
		<input type="hidden" name="hidGyosyaCd">
		<input type="hidden" name="hidSyokuzaiCd">
		<input type="hidden" name="txtHonbuTanKa">
		<input type="hidden" name="txtTenpoTanKa">
		<input type="hidden" name="hidID">
		<input type="hidden" name="hidHonbuUpFlg" value="0"><!--本部売価更新フラグ-->		
		<input type="hidden" name="hidTenpoUpFlg" value="0"><!--店舗売価更新フラグ-->				
<%			
	next
%>
</form>
<!--更新ボタン押下時にvalueを設定→END-->

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
</form>

<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
