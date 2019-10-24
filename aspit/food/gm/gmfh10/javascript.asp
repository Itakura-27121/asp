<%
'************************************************************************
'*  ファイル名　  : javascript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 取扱商品ﾏｽﾀのJavascript関数
'*  備考　　　　　:
'*  更新履歴	  : 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>

<script Language="JavaScript">
<!--


//■■■■■■Commandﾎﾞﾀﾝ処理■■■■■■


//コマンドボタン動作処理
function asjkensakuimg1(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";}
}
function asjkensakuimg2(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";}
}
function asjShinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function asjShinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}

function asjmenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function asjmenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function asjtopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function asjtopimg2()
{
document.topimg.src="../images/top.gif";
}

function asjTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function asjTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}


//プログラム終了確認
function csjAskEnd()
{
	<% csAskEnd "取扱商品マスタ" %>
	return true;
}

var SubWin_Input;
//新規画面・更新画面を表示
function asjOpenSubWindow(xURL,xGyosha,xCD,xPhase)
{
	SubWin_Input = window.open(xURL + "?hidGyosyaCd=" + xGyosha + "&hidPhase=" + xPhase + "&hidSyokuzaiCD=" + xCD
				,"SubWin_Input"
				,"width=880,height=700,top=0,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes");
}

//SUB画面を閉じる
function csjCloseSubwin_Input()
{
	if (SubWin_Input==null){
		return true;
	}
	if (SubWin_Input.closed){
		return true;
	}else{
		SubWin_Input.close();
	}
}



//-->
</script>