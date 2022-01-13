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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : 2005/03/03 Ver 001 版数を001とする  by 元野
'*                : Rev 22.1.12 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
//ボタンが有効か否かの判定
function afIsEnabled(obj) 
{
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
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "配送カレンダー（締時間）" %>
	return true;
}

//日付妥当性チェック
function asChkDate()
{
	//妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.TaishoFrom_Year", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Month", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Day" %>
			     
	<% csChkDate "parent.fraList.document.frmSearch.TaishoTo_Year", _
			     "parent.fraList.document.frmSearch.TaishoTo_Month", _
			     "parent.fraList.document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "parent.fraList.document.frmSearch.TaishoFrom_Year", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Month", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Day", _
					 "parent.fraList.document.frmSearch.TaishoTo_Year", _
					 "parent.fraList.document.frmSearch.TaishoTo_Month", _
					 "parent.fraList.document.frmSearch.TaishoTo_Day" %>
	return true;
}

//検索開始
function KensakuKaishi()
{
    if (afIsEnabled(document.imgKensaku)) {
        if(asChkDate()){

            asDisableButtons();

            parent.fraCommand.document.frmSend.hidHyoujikensu.value = parent.fraList.document.frmSearch.selHyoujiKensuList.value
            var apstrFrom = afFormat_Date(parent.fraList.document.frmSearch.TaishoFrom_Year.value,parent.fraList.document.frmSearch.TaishoFrom_Month.value,parent.fraList.document.frmSearch.TaishoFrom_Day.value); 
            var apstrTo = afFormat_Date(parent.fraList.document.frmSearch.TaishoTo_Year.value,parent.fraList.document.frmSearch.TaishoTo_Month.value,parent.fraList.document.frmSearch.TaishoTo_Day.value); 
            parent.fraCommand.document.frmSend.hidTaishoFrom.value = apstrFrom;
            parent.fraCommand.document.frmSend.hidTaishoTo.value = apstrTo;

            parent.fraCommand.document.frmSend.hidJCenter.value =parent.fraList.document.frmSearch.selCenterList.value
            parent.fraCommand.document.frmSend.hidJPattern.value =parent.fraList.document.frmSearch.selPatternList.value


            if(parent.fraList.document.frmSearch.rdoJoken[0].checked==true){ 
                //配送
                parent.fraList.document.frmSearch.action="meisai.asp";
            }else{
                //締時間
                parent.fraList.document.frmSearch.action="meisai_shime.asp";
            }
            parent.fraList.document.frmSearch.submit();
        }
    }
}
//検索ボタン有効化
function asEnableButtons()
{
    imgKensaku.removeAttribute("disabled");
    imgKensaku.src="../images/kensakukaishi.gif";
}
//検索ボタン無効化
function asDisableButtons()
{
    imgKensaku.setAttribute("disabled", true);
    imgKensaku.src="../images/kensakukaishi_disable.gif";
}
//入力部初期表示
function asMKHTML_Nyuryoku()
{
alert(parent.fraList.document.frmSearch.TaishoFrom_Year.value,parent.fraList.document.frmSearch.TaishoFrom_Month.value,parent.fraList.document.frmSearch.TaishoFrom_Day.value);
alert(parent.fraList.document.frmSearch.TaishoTo_Year.value,parent.fraList.document.frmSearch.TaishoTo_Month.value,parent.fraList.document.frmSearch.TaishoTo_Day.value);

	parent.fraCommand.document.frmSend.hidHyoujikensu.value = parent.fraList.document.frmSearch.selHyoujiKensuList.value
	var apstrFrom = afFormat_Date(parent.fraList.document.frmSearch.TaishoFrom_Year.value,parent.fraList.document.frmSearch.TaishoFrom_Month.value,parent.fraList.document.frmSearch.TaishoFrom_Day.value); 
	var apstrTo = afFormat_Date(parent.fraList.document.frmSearch.TaishoTo_Year.value,parent.fraList.document.frmSearch.TaishoTo_Month.value,parent.fraList.document.frmSearch.TaishoTo_Day.value); 

	parent.fraCommand.document.frmSend.hidTaishoFrom.value = apstrFrom;
	parent.fraCommand.document.frmSend.hidTaishoTo.value = apstrTo;

alert(parent.fraList.document.frmSearch.selCenterList.value);
alert(parent.fraList.document.frmSearch.selPatternList.value);

	parent.fraCommand.document.frmSend.hidJCenter.value =parent.fraList.document.frmSearch.selCenterList.value
	parent.fraCommand.document.frmSend.hidJPattern.value =parent.fraList.document.frmSearch.selPatternList.value

	if(parent.fraList.document.frmSearch.rdoJoken[0].checked==true){ 
		//配送
		parent.fraCommand.document.frmSend.action="nyuryoku.asp";
	}else{
		//締時間
		parent.fraCommand.document.frmSend.action="nyuryoku_shime.asp";
	}

	parent.fraCommand.document.frmSend.submit();
}

var subWin;
function asCloseSubwin()
{
	if (parent.fraList.subWin==null){return true;}
	if (parent.fraList.subWin.closed){
		return true;
	}else{
		parent.fraList.subWin.close();
	}
}

//日付編集
function afFormat_Date(apstrYear,apstrMonth,apstrDay)
{
	var asstrDate;

	asstrDate = apstrYear;
	//From月のフォーマット
	if (apstrMonth < 10){
		asstrDate = asstrDate + "/0" + apstrMonth;
	}else{
		asstrDate = "" + asstrDate + "/" +apstrMonth;
	}
	//From日のフォーマット
	if (apstrDay < 10){
		asstrDate = asstrDate + "/0" + apstrDay;
	}else{
		asstrDate = "" + asstrDate + "/" +apstrDay;
	}
	return asstrDate;			
}

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}

-->
</script>

</head>
<body onunload="asCloseSubwin();">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td NOWRAP>
	<!--コマンドボタン-->
	<table ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
			<tr>
				<!--閉じるボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTojiruimg1();" onMouseOut="afTojiruimg2()">
					<img SRC="../images/tojiru.gif" name="imgTojiru" alt="前画面へ戻る" onclick="JavaScript:asWindowClose();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%	if Request("hidProcID") <> "" then%>	
<%	else%>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
<% end if%>
	</table>
	</td></tr>
	</table>

<!--入力部へ-->
<form action="nyuryoku.asp" method="POST" name="frmSend" target="fraUpdate">
	<input type="hidden" name="hidHyoujikensu">  
	<input type="hidden" name="hidTaishoFrom">  
	<input type="hidden" name="hidTaishoTo">  
	<input type="hidden" name="hidJCenter">
	<input type="hidden" name="hidJPattern">
	<input type="hidden" name="hidPhase" value="0">
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>

