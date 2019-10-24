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
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴　      : 2009/02/24 Ver 001 版数を001とする  by 片平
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

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afKoushinimg1()
{
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function afKoushinimg2()
{
	if (imgKoushin.disabled==false){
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
	
    //企業未選択時
    //if (parent.fraKensaku.document.frmSearch.selKigyo.value=="NOSELECT") {
    if (parent.fraKensaku.document.frmSearch.selKigyo.value=="") {
        alert("企業を指定して下さい。");
        return false;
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

    //明細部[出荷数量・単価入力部]表示時のみ
    //明細表示(明細内容を編集後等)時に検索実行を確認する
    if(parent.fraMeisai.document.forms.frmMeisai != undefined){
        if(parent.fraMeisai.document.forms.frmMeisai.txtHacchuryo != undefined && parent.fraMeisai.document.forms.frmMeisai.txtTanka != undefined){
            if (confirm('更新されていませんが、検索してよろしいですか？')==false){
                return false;
            }
        }
    }
	
	//ボタン制御
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";
	
	//表示件数(改ページ)
	frmKensaku.selKensu.value = parent.fraKensaku.document.frmSearch.selKensu.value;
	//仕入先CD
	frmKensaku.hidKigyoCd.value = parent.fraKensaku.document.frmSearch.hidKigyoCd.value;
	//仕入先営業所CD
	//frmKensaku.hidEigyosyoCd.value = parent.fraKensaku.document.frmSearch.hidEigyosyoCd.value;
	frmKensaku.hidEigyosyoCd.value = parent.fraKensaku.document.frmSearch.selEigyo.value;	
	
	//企業CD(選択しているもの)
	frmKensaku.hidselKigyo.value = parent.fraKensaku.document.frmSearch.selKigyo.value;
	frmKensaku.hidKigyoIdx.value = parent.fraKensaku.document.frmSearch.KigyoList.selectedIndex;
	//配送(選択しているもの)
	frmKensaku.hidHaisoG.value = parent.fraKensaku.document.frmSearch.selHaisoG.value;
	frmKensaku.hidHaisoR.value = parent.fraKensaku.document.frmSearch.selHaisoR.value;	
	
	
	
	
	//納品日(年・月・日)
	frmKensaku.hidYear.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Year.value;
	frmKensaku.hidMonth.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Month.value;
	frmKensaku.hidDay.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Day.value;
	//日付編集
	frmKensaku.hidDate.value = parent.fraKensaku.document.frmSearch.selSyukkabi_Year.value + '/';
	frmKensaku.hidDate.value = frmKensaku.hidDate.value + parent.fraKensaku.document.frmSearch.selSyukkabi_Month.value + '/';
	frmKensaku.hidDate.value = frmKensaku.hidDate.value + parent.fraKensaku.document.frmSearch.selSyukkabi_Day.value;
	//対象(相場品 or 食材単品)区分値
	frmKensaku.hidTaisyou.value = parent.fraKensaku.document.frmSearch.hidTaisyou.value;
	//対象(食材単品時)食材CD
	frmKensaku.hidShokuzaiCd.value = parent.fraKensaku.document.frmSearch.hidShokuzaiCd.value;
	//Cookie保存
	parent.fraKensaku.afSetDefaultKensu();	
	frmKensaku.submit();
}

//数値チェック
function afChkNumber(apCtlNm,aglngKeta,aglngKeta1,aglngKeta2)
{
	csFuncToHankaku(apCtlNm);															//全角⇒半角
	if (aglngKeta1==0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};								//数値チェック
	} else {
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};						//桁数チェック
}


<%
	'JavaScript共通関数
	call csFuncIsNumeric
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
'	call csFuncChkSQL
'	call csFuncChkZenkaku
%>

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "食材別出荷入力" %>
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
				 onclick="if(asChkDate()){asClkKensaku();}" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--更新ボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
				<img src="../images/koushin.gif" name="imgKoushin" alt="更新"
				 onclick="if(parent.fraMeisai.ChkKoushin()){if(confirm('更新します、よろしいですか？')){parent.fraMeisai.CommandRedrawNone();this.disabled=true;parent.fraMeisai.KoushinKaishi();}}" border="0" width="90" height="18"></a></td>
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
<%
	Case Else
		'初期表示
%>		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索"
				 onclick="if(asChkDate()){asClkKensaku();}" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--更新ボタン(使用不可)-->
			<td nowrap align="center">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" width="90" height="18"></td>
		</tr>
<%
	End Select
%>		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"
				 onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"
				 onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
	</td></tr>
	</table>
	
	<!--更新-->
	<form action="list.asp" method="post" name="frmKensaku" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidEigyosyoCd" value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidselKigyo">
		<input type="hidden" name="hidHaisoG">		
		<input type="hidden" name="hidHaisoR">		
		<input type="hidden" name="hidDate">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="selKensu" value="">
		<input type="hidden" name="hidYear" value="">
		<input type="hidden" name="hidMonth" value="">
		<input type="hidden" name="hidDay" value="">
		<input type="hidden" name="hidKigyoIdx" value="">
		<input type="hidden" name="hidTaisyou" value="">
		<input type="hidden" name="hidShokuzaiCd" value="">	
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

