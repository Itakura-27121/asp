<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名 : command.asp
'*  機能概要   : コマンド画面を表示
'*  備考       :
'*  更新履歴   : Rev.12.6.22 新規作成 by 田坂
'************************************************************************
%>
<html>

<%Call asCreateHtml_Head %>

<script type="text/javascript" src="../../common/javascript/jquery.js"></script>
<script type="text/javascript">
//=================================================
// 画面ロード時
//=================================================
$(function () {
    //------------------------------------------------
    // 検索押下時処理
    //------------------------------------------------
    $("#idKensaku").click(function () {
        //検索区分をセット
        parent.fraKensaku.frmKensaku.hidSearchKubun.value='0';

        //検索処理
        asjKensaku();
    });

    //------------------------------------------------
    // 受注済検索押下時処理
    //------------------------------------------------
    $("#idJutyuzumiKensaku").click(function () {
        //検索区分をセット
        parent.fraKensaku.frmKensaku.hidSearchKubun.value='1';

        //検索処理
        asjKensaku();
    });

    //------------------------------------------------
    // 更新押下時処理
    //------------------------------------------------
    $("#idKousin").click(function () {
        //更新処理
        asjKousin();
    });

    //必ずコマンド部の後に検索部を読み込む
    if (parent.fraKensaku.location.href.indexOf('null.asp') != -1) {
        parent.fraKensaku.location.href = "kensaku.asp";
    }

})

//検索
function asjKensaku() {
    
    if ('<%=Request("Updatable") %>' == '1') {
        //明細表示時のみ確認メッセージを表示
	    if (confirm("入力データはクリアされます。よろしいですか？")==false){
		    return;
	    }
    }

    //入力チェック
    if (!csjInputCheckForSearch()) {
        return;
    }

    //ボタン押下不可
    asjButtonDisabled();

    //クッキー保存
	parent.fraKensaku.asjSaveCookieData();

    //待ち画面表示
    asjDisplayWateScreen('検索');

    //検索開始時刻をセット
    parent.fraKensaku.frmKensaku.SearchStartTime.value='<%= cfSetDatetime() %>';

    //発注分類区分をセット(業態発注分類を選択時、1をセットする)
    var jSelectedHattyuuBunruiText
    jSelectedHattyuuBunruiText = parent.fraKensaku.frmKensaku.selHattyuBunrui.options(parent.fraKensaku.frmKensaku.selHattyuBunrui.selectedIndex).text;
    if (jSelectedHattyuuBunruiText.substring(0,4) == '(業態)') {
        parent.fraKensaku.frmKensaku.hidHattyuuBunruiKubun.value='1';
    }else {
        parent.fraKensaku.frmKensaku.hidHattyuuBunruiKubun.value='0';
    }

    //送信
    parent.fraKensaku.document.frmKensaku.submit();
}

//入力チェック(検索時)
function csjInputCheckForSearch() {
<%	Call csFuncChkSyokuzaiCd %> //食材コードチェック
<%	Call csFuncChkSQL %>        //SQL文チェック
<%	Call csFuncChkComma %>      //カンマ有無チェック
<%	Call csFuncNumcompare %>    //数値大小比較チェック
<%	Call csFuncChkLength %>     //文字数チェック
    
    //店舗必須チェック
    if (parent.fraKensaku.frmKensaku.selTenpo.value == 0){
        parent.fraKensaku.frmKensaku.selTenpo.focus();
        alert('店舗を選択してください');
        return false;
    }

    //納品日妥当性チェック
    <% csChkDate "parent.fraKensaku.frmKensaku.selYear", "parent.fraKensaku.frmKensaku.selMonth", "parent.fraKensaku.frmKensaku.selDay" %>

    //食材コードFromチェック
    csFuncChkSQL(parent.fraKensaku.frmKensaku.txtFromCd);
    csFuncChkComma(parent.fraKensaku.frmKensaku.txtFromCd);
    if (!csFuncChkSyokuzaiCd(parent.fraKensaku.frmKensaku.txtFromCd,'',true)) {
        return false;
    }

    //食材コードToチェック
    csFuncChkSQL(parent.fraKensaku.frmKensaku.txtToCd);
    csFuncChkComma(parent.fraKensaku.frmKensaku.txtToCd);
    if (!csFuncChkSyokuzaiCd(parent.fraKensaku.frmKensaku.txtToCd,'',true)) {
        return false;
    } 

	//大小チェック
	if (csFuncNumcompare(parent.fraKensaku.frmKensaku.txtFromCd,parent.fraKensaku.frmKensaku.txtToCd)==false){
        return false;
    };

    //食材名称チェック
    csFuncChkSQL(parent.fraKensaku.frmKensaku.txtSyokuzaiNm);
    csFuncChkComma(parent.fraKensaku.frmKensaku.txtSyokuzaiNm);
    if (csFuncChkLength(parent.fraKensaku.frmKensaku.txtSyokuzaiNm,50)==false){return false};
    return true;
}

//更新
function asjKousin() {

    //入力チェック
    if (!csjInputCheckForUpdate()) {
        return;
    }
    
	if (confirm("更新します。よろしいですか？")==false){
		return;
	}

    //ボタン押下不可
    asjButtonDisabled();

    //待ち画面表示
    asjDisplayWateScreen('更新');

    parent.fraList.frmKoushin.hidUpdateFlag.value='1';

	parent.fraList.document.frmKoushin.action="meisai.asp";
    //送信
    parent.fraList.document.frmKoushin.submit();
}

//入力チェック(ページ遷移・更新時)
function csjInputCheckForUpdate() {
    
    if (!parent.fraList.ChkKoushin()) {
        return false;
    }
    return true;
}

//ボタン押下不可
function asjButtonDisabled() {
    //検索ボタン押下不可
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
    //受注済検索ボタン押下不可
	document.imgJutyuzumiKensaku.disabled=true;
	document.imgJutyuzumiKensaku.src="../images/jutyuzumi_disable.png";
    //更新ボタン押下不可
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";

    //明細部ボタン押下不可
    if ('<%=Request("Updatable") %>' == '1') {
        parent.fraList.ajDisable(true);
    }
}

//ボタン押下可
function asjButtonEnabled() {
    //検索ボタン押下可
	document.imgKensaku.disabled=false;
	document.imgKensaku.src="../images/kensakukaishi.gif";
    //受注済検索ボタン押下可
	document.imgJutyuzumiKensaku.disabled=false;
	document.imgJutyuzumiKensaku.src="../images/jutyuzumi.png";

    if ('<%=Request("Updatable") %>' == '1') {

        //更新ボタン押下可
	    document.imgKoushin.disabled=false;
	    document.imgKoushin.src="../images/koushin.gif";

        //明細部ボタン押下可
        parent.fraList.ajDisable(false);
    }
}

//待ち画面表示
function asjDisplayWateScreen(jMassage) {
    showModelessDialog("wait.asp?message="+jMassage,window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
}

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgJutyuzumiKensaku1(){
	if (imgJutyuzumiKensaku.disabled==false){
		document.imgJutyuzumiKensaku.src="../images/jutyuzumi_on.png";}
}
function imgJutyuzumiKensaku2(){
	if (imgJutyuzumiKensaku.disabled==false){
		document.imgJutyuzumiKensaku.src="../images/jutyuzumi.png";}
}
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
function imgTop2(){
	document.imgTop.src="../images/top.gif";}

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd P_CON_TITLE %>
	return true;
}

</script>

<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<!--検索ボタン(使用可)-->
	<tr>
        <td align="center" NOWRAP>
		    <a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		        <img SRC="../images/kensakukaishi.gif" id="idKensaku" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18"></a></td>
    </tr>
	<tr>
        <td align="center" nowrap>
		    <a href="#" target="_self" onMouseOver="imgJutyuzumiKensaku1();" onMouseOut="imgJutyuzumiKensaku2();">
		        <img src="../images/jutyuzumi.png" id="idJutyuzumiKensaku" name="imgJutyuzumiKensaku" alt="受注済検索" border="0" width="90px" height="18px"></a></td>
        <!--ﾒﾆｭｰに戻るボタン(使用可)-->
        <td align="center" NOWRAP>
		    <a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		        <img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
    </tr>
	<tr>
<%
	if Request("Updatable") = "1" then
%>
	<!--更新ボタン(使用可)-->
        <td align="center" NOWRAP>
		    <a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		        <img SRC="../images/koushin.gif" id="idKousin" name="imgKoushin" alt="更新" border="0" WIDTH="90" HEIGHT="18"></a></td>
<%
	else
%>
	<!--更新ボタン(使用不可)-->
        <td align="center" NOWRAP>
		    <img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td>
<%
	end if
%>
        <!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
        <td align="center" NOWRAP>
		    <a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		        <img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
    </tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		<form action="wait.asp" method="POST" name="frmWait" target="WaitWindow"></form>

	</table>
	
</body>
</html>
