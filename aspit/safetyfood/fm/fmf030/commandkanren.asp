<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : commandkanren.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<%
Dim apintTransFlg           '遷移ﾌﾗｸﾞ(食材関連付ﾏｽﾀから遷移時:0 業者企業食材ﾏｽﾀより遷移時:1)

	'ﾒｲﾝ
	call Main
	
Sub Main()
   
    '引継遷移ﾌﾗｸﾞ
    apintTransFlg=cstr(Request("hidTransFlg"))
    
end sub
%>
<script Language="JavaScript">
<!--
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
function asjTojiruimg1()
{
    document.tojiruimg.src="../images/tojiru_on.gif";
}
function asjTojiruimg2()
{
    document.tojiruimg.src="../images/tojiru.gif";
}

//検索
var xTransFlg
function afKensaku()
{
    if (afIsEnabled(document.imgKensaku)) {
        asCloseWin();
        afDisable();
        //if (xTransFlg!=1){
        //	parent.window.opener.parent.fraCommand.afDisable();
        //}
        //入力チェック
        if(parent.fraKensaku_k.afjNyuryokuChk()==false){
            afDisOffKensaku();
            //if (xTransFlg!=1){
            //	parent.window.opener.parent.fraCommand.afDisOffKensaku();
            //}
            return false;
        }
        parent.fraKensaku_k.frmKensaku.submit();
    }
}

function asCloseWin()
{
	if (parent.fraKensaku_k.subWin==null){
		return true;
	}
	if (parent.fraKensaku_k.subWin.closed){
		return true;
	}else{
		parent.fraKensaku_k.subWin.close();
		return true;
	}
}
//2重クリック防止
function afDisable() {
    imgKensaku.src = "../images/kensakukaishi_disable.gif"
	imgKensaku.setAttribute("disabled", true);
}
//2重クリック解除
function afDisOffKensaku(){
	imgKensaku.src="../images/kensakukaishi.gif"
	imgKensaku.removeAttribute("disabled");
}
-->
</script>
</head>

<body onunload="asCloseWin();">
	<!--コマンドボタン-->
	<table width="110px" align="center" class="tblCommand">
		<!--検索ボタン-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensaku();" border="0" width="90" height="18"></a></td>
		</tr>
		<!--閉じる-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="asjTojiruimg1()" onMouseOut="asjTojiruimg2()">
			<img src="../images/tojiru.gif" name="tojiruimg" alt="閉じる" onclick="asCloseWin();parent.close()" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
</body>
</html>

