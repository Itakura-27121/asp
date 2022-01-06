<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'*              : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'*              : 2011/04/28 Ver 11.4.28 ﾏｽﾀ単価反映ボタンを追加 by 江﨑
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afKoushinimg1()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function afKoushinimg2()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin.gif";
	}
}
function afMenuimg1()
{
	document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
	document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
	document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
	document.imgTop.src="../images/top.gif";
}
function afMstKoushinimg1()
{
	if (afIsEnabled(document.imgMstKoushin)) {
		document.imgMstKoushin.src="../images/msttankahanei_on.gif";
	}
}
function afMstKoushinimg2()
{
	if (afIsEnabled(document.imgMstKoushin)) {
		document.imgMstKoushin.src="../images/msttankahanei.gif";
	}
}


//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "parent.fraKensaku.document.frmSearch.selSyukkabi_Year",_
				 "parent.fraKensaku.document.frmSearch.selSyukkabi_Month",_
				 "parent.fraKensaku.document.frmSearch.selSyukkabi_Day" %>
	return true;
}

//検索ﾎﾞﾀﾝｸﾘｯｸ時
function asClkKensaku()
{
	var subWin;
	
	//サブウィンドウを閉じる
	if (parent.fraKensaku.subWin!=null) {
		parent.fraKensaku.subWin.close();
	}
	
	//伝票番号空白時
	if (parent.fraKensaku.document.frmSearch.hidTaisyou.value=="1"
	 && parent.fraKensaku.document.frmSearch.hidShokuzaiCd.value=="") {
		alert("食材を指定して下さい。");
		return false;
	}
	
	//検索結果表示状態で入力変更がある場合の再検索実行確認
	//入力内容変更フラグONの場合に検索実行を問合せる
	if (parent.fraTitle.document.frmKensaku.hidTanChgFlg.value=="1"){
		if (confirm('入力変更した内容が破棄されますがよろしいですか？')==false){
			return false;
		}else{
			//入力内容変更フラグOFF
			parent.fraTitle.document.frmKensaku.hidTanChgFlg.value = 0
		}
	}
	
	//ボタン制御
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/koushin_disable.gif";
	document.imgMstKoushin.setAttribute("disabled", true);
	document.imgMstKoushin.src="../images/msttankahanei_disable.gif";
	
	//表示件数(改ページ)
	frmUpdTanka.selKensu.value = parent.fraKensaku.document.frmSearch.selKensu.value;
	//仕入先CD
	frmUpdTanka.hidKigyoCd.value = parent.fraKensaku.document.frmSearch.hidKigyoCd.value;
	//仕入先営業所CD
	frmUpdTanka.hidTenpoCd.value = parent.fraKensaku.document.frmSearch.hidTenpoCd.value;
	//企業CD(選択しているもの)
	frmUpdTanka.hidselKigyo.value = parent.fraKensaku.document.frmSearch.selKigyo.value;
	frmUpdTanka.hidKigyoIdx.value = parent.fraKensaku.document.frmSearch.KigyoList.selectedIndex;
	//納品日(年・月・日)
	frmUpdTanka.hidYear.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Year.value;
	frmUpdTanka.hidMonth.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Month.value;
	frmUpdTanka.hidDay.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Day.value;
	//日付編集
	frmUpdTanka.hidDate.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Year.value + '/';
	frmUpdTanka.hidDate.value = frmUpdTanka.hidDate.value + parent.fraKensaku.document.frmSearch.selSyukkabi_Month.value + '/';
	frmUpdTanka.hidDate.value = frmUpdTanka.hidDate.value + parent.fraKensaku.document.frmSearch.selSyukkabi_Day.value;
	//対象(相場品 or 食材単品)区分値
	frmUpdTanka.hidTaisyou.value = parent.fraKensaku.document.frmSearch.hidTaisyou.value;
	//対象(食材単品時)食材CD
	frmUpdTanka.hidShokuzaiCd.value = parent.fraKensaku.document.frmSearch.hidShokuzaiCd.value;
	frmUpdTanka.submit();
	
	// クッキー保存
	parent.fraKensaku.afSetDefaultKensu();
}
//更新チェック(更新ボタン押下時)
function KousinChk()
{
	var xTankaErrFlg;
	
	//明細部数量・単価チェック
	for (var xIdx=0; xIdx<parent.fraList.document.frmList.hidKensu.value; xIdx++) {
		
		//変更単価整合性チェック
		if ((parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value!="")
		 && (parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value!=null)){
			if (afChkNumber(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx],7,2,10)==false) {
				return false;
			}
		}
		
		//相場品区分<>2(相場品)のみ単価値マスタ整合チェック
		if (parent.fraList.document.frmList.elements["hidSoubaKbn"+xIdx].value!=2){
			xTankaErrFlg=false;
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKHKTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKHSTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKZHKTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKZHSTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKGHKTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKGHSTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKGZHKTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)==Number(parent.fraList.document.frmList.elements["hidWKGZHSTanka"+xIdx].value)) { xTankaErrFlg=true; }
			if (xTankaErrFlg == false){
				alert("マスタに登録されていない単価は入力できません");
				parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].focus();
				return false;
			}
			//更新区分＝『0：更新』
			parent.fraList.document.frmList.hidMst.value=0;
		}
		
		//マイナスチェック
		if (Number(parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].value)<0){
			alert("マイナス単価は入力できません");
			parent.fraList.document.frmList.elements["txtHenTanka"+xIdx].focus();
			return false;
		}
	}
	return true;
}

//更新チェック(更新ボタン押下時)
function KousinChk2()
{
	if (confirm('ﾏｽﾀ単価で伝票を更新しますが、よろしいですか？') == false) {
		return false;
	} else {
		//更新区分＝『1：ﾏｽﾀ単価更新』
		parent.fraList.document.frmList.hidMst.value=1;
	}
	return true;
}
//数値チェック
function afChkNumber(apCtlNm,aglngKeta,aglngKeta1,aglngKeta2)
{
	//全角⇒半角
	csFuncToHankaku(apCtlNm);
	if (aglngKeta1==0){
		//数値チェック
		if (csFuncIsNumeric(apCtlNm)==false){return false};
	} else {
		//数値チェック
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};
	}
	//桁数チェック
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};
}

//データ更新開始
function KoushinKaishi()
{
	//ボタン制御
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/koushin_disable.gif";
	document.imgMstKoushin.setAttribute("disabled", true);
	document.imgMstKoushin.src="../images/msttankahanei_disable.gif";
	//ワーク更新 → 更新バッチ起動 → 処理結果待ち
	parent.fraList.document.frmList.hidPhase.value=2;
	parent.fraList.document.frmList.submit();
}

//サブウィンドウが開いている時は消す
function asWindowChk(){
	var subWin;
	//サブウィンドウを閉じる
	if (parent.fraKensaku.subWin!=null) {
		parent.fraKensaku.subWin.close();
	}
}

<%
	'JavaScript共通関数
'	call csFuncIsCode
'	call csFuncIsBlank
	call csFuncIsNumeric
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
'	call csFuncChkSQL
'	call csFuncChkZenkaku
%>

function asOnClickKensaku() {
    if (afIsEnabled(document.imgKensaku) && asChkDate()) {
        asClkKensaku();
    }
}

function asOnClickKoushin() {
    if (afIsEnabled(document.imgKoushin) && KousinChk()) {
        KoushinKaishi();
    }
}

function asOnClickMstKoushin() {
    if (afIsEnabled(document.imgMstKoushin) && KousinChk2()) {
        KoushinKaishi();
    }
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "出荷単価一括変更" %>
	return true;
}
//-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" border="0" cellspacing="0" cellpadding="0">
<%
	Select Case Request("hidCommandPhase")
	Case "1"
		'検索結果表示後	
%>		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索"
				 onclick="asOnClickKensaku()" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--更新ボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
				<img src="../images/koushin.gif" name="imgKoushin" alt="更新"
				 onclick="asOnClickKoushin()" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--ﾏｽﾀ単価更新ボタン(対象：商品指定の場合のみﾏｽﾀ単価更新)-->
			<%if cstr(Request("hidTaisyou"))="1" then%>
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMstKoushinimg1()" onMouseOut="afMstKoushinimg2()">
				<img src="../images/msttankahanei.gif" name="imgMstKoushin" alt="ﾏｽﾀ単価更新"
				 onclick="asOnClickMstKoushin()" border="0" width="90" height="18"></a></td>
			<%else%>
				<td nowrap align="center">
					<img src="../images/msttankahanei_disable.gif" name="imgMstKoushin" alt="" border="0" width="90" height="18"></td>
			<%end if%>
		</tr>
<%
	Case "2"
		'更新処理中
%>		<tr>
			<!--検索ボタン(使用不可)-->
			<td nowrap align="center">
				<img src="../images/kensakukaishi_disable.gif" name="imgKensaku" alt="" border="0" width="90" height="18"></td>
		</tr>
		<tr>
			<!--更新ボタン(使用不可)-->
			<td nowrap align="center">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" width="90" height="18"></td>
		</tr>
		<tr>
			<!--ﾏｽﾀ単価更新ボタン(使用不可)-->
			<td nowrap align="center">
				<img src="../images/msttankahanei_disable.gif" name="imgMstKoushin" alt="" border="0" width="90" height="18"></td>
		</tr>
<%
	Case Else
		'初期表示
%>		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索"
				 onclick="asOnClickKensaku()" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--更新ボタン(使用不可)-->
			<td nowrap align="center">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" width="90" height="18"></td>
		</tr>
		<tr>
			<!--ﾏｽﾀ単価更新ボタン(使用不可)-->
			<td nowrap align="center">
				<img src="../images/msttankahanei_disable.gif" name="imgMstKoushin" alt="" border="0" width="90" height="18"></td>
		</tr>
<%
	End Select
%>		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"
				 onclick="if(afAskEnd()){asWindowChk();frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"
				 onclick="if(afAskEnd()){asWindowChk();frmLogin.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
	</td></tr>
	</table>
	
	<!--更新-->
	<form action="list.asp" method="post" name="frmUpdTanka" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidTenpoCd" value="<%=Request("hidTenpoCd")%>">
		<input type="hidden" name="hidselKigyo">
		<input type="hidden" name="hidDate">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="selKensu" value="">
		<input type="hidden" name="hidYear" value="">
		<input type="hidden" name="hidMonth" value="">
		<input type="hidden" name="hidDay" value="">
		<input type="hidden" name="hidKigyoIdx" value="">
		<input type="hidden" name="hidTaisyou" value="">
		<input type="hidden" name="hidShokuzaiCd" value="">
		<input type="hidden" name="hidMst" value="0">
	</form>
	
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"
	 onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	
</body>
</html>

