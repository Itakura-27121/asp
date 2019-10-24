<%
'************************************************************************
'*  ファイル名  : html.asp
'*  機能概要    : 共通レイアウト
'*  備考        :
'*  更新履歴    : 2011/03/25 Ver 001 新規作成 by 鈴木
'*              : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*              : Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*              : Rev 12.6.7 PC以外の仕入先別発注入力で発注数が増えるバグを修正 by 田坂
'*              : Rev 13.2.8 検索データ無し時にワークが作り変えられるバグ修正 by 鈴木
'*          　  : Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	'以下定数は、WH_発注入力更新のSELECT順に合わせる
	Const G_CON_SYOKUNM   = 0		'食材名称
	Const G_CON_KIKAKUNM  = 1		'規格
	Const G_CON_IRISU     = 2		'入数
	Const G_CON_SUMISU    = 3		'発注済量
	Const G_CON_SU        = 4		'発注数量
	Const G_CON_HACHUTANI = 5		'発注単位
	Const G_CON_NOUHIN    = 6		'納品日
	Const G_CON_TANKA     = 7		'単価
	Const G_CON_KINGAKU   = 8		'金額
	Const G_CON_ZENWEEK   = 9		'前週実績
	Const G_CON_ZENDATE   = 10	'前回発注日
	Const G_CON_ZENSU     = 11	'前回実績
	Const G_CON_MENUSU    = 12	'ﾒﾆｭｰ分
	Const G_CON_TANKATANI = 13	'単価単位
	Const G_CON_SHIIRENM  = 14	'仕入先名
	Const G_CON_DAINM     = 15	'大分類名
	Const G_CON_SYOKUCD   = 16	'食材ｺｰﾄﾞ
	Const G_CON_AUTOSU    = 17	'自動計算分
	Const G_CON_ZAIKO     = 18	'在庫数（適正在庫では、棚卸数）
	Const G_CON_HANEIDATE = 19	'反映期限
	Const G_CON_HACHUHO   = 20	'発注方法
	Const G_CON_HACHUTEN  = 21	'発注点
	Const G_CON_TEKISEI   = 22	'適正在庫
	Const G_CON_ANZEN     = 23	'安全在庫
	Const G_CON_TEIRYO    = 25	'定量数
	Const G_CON_TEKIYO    = 26	'摘要
	Const G_CON_TEKIYOKBN = 27	'摘要区分
	
%>

<%
Sub asHTMLHeaderKensaku_Webkit(xPhase)
'************************************************************************
'*  関数名		: Sub asHTMLHeader_Webkit() 
'*  版数		: 001
'*  機能概要	: 検索画面ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: xDispPhase : フェーズ
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<%If xPhase = 2 Then%>
<title>食材別発注入力検索</title>
<%Else%>
<title>発注入力検索</title>
<%End If%>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/ecl.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
End Sub
%>

<%
Sub asHTMLHeaderMeisai_Webkit(xPhase)
'************************************************************************
'*  関数名		: Sub asHTMLHeaderMeisai_Webkit() 
'*  版数		: 001
'*  機能概要	: 明細画面ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: xDispPhase : フェーズ
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<%If xPhase = G_CON_PHASE_SYOKUZAI Then%>
<title>食材別発注入力</title>
<%Else%>
<title>発注入力</title>
<%End If%>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/check.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<%
'iScroll用スクリプト
If agintError = 0 Then
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call csHTMLiScrollScript(56, 56)
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call csHTMLiScrollScript(42, 35)
	End If
End If
%>
<%
End Sub
%>

<%
Sub asHTMLReSearch_PC()
'************************************************************************
'*  関数名　　: Sub asHTMLReSearch_PC() 
'*  版数　　　: 001
'*  機能概要　: 再検索実行(PC向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function SaiKensaku()
{
	//再検索開始
	parent.fraKensaku.document.frmKensaku.submit();
}
//-->
</script>
<body OnLoad="SaiKensaku();"></body>
<%
End Sub
%>

<%
Sub asHTMLReturnForm_Webkit()
'************************************************************************
'*  関数名　　: Sub asHTMLReturnForm_Webkit() 
'*  機能概要　: 戻るフォームの作成(Webkit向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'*  更新履歴　: Rev 12.6.7 PC以外の仕入先別発注入力で発注数が増えるバグを修正 by 田坂
'************************************************************************
%>
<%'ﾄｯﾌﾟ画面に戻る%>
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmBackTop" target="_self" onsubmit="return false">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>
<%'検索画面に戻る%>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
  'ﾀﾌﾞﾚｯﾄ%>
<form action="kensaku_ipad.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'ｽﾏｰﾄﾌｫﾝ%>
<form action="kensaku_iphone.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
	<input type="hidden" name="hidDispPhase"       value="<%= agDispPhase%>">
	<input type="hidden" name="hidKamoku"          value="<%= aglngKamokuCd%>">
	<input type="hidden" name="hidTenpoCd"         value="<%= aglngTenpoCd%>">
	<input type="hidden" name="hidBumonCd"         value="<%= aglngBumonCd%>">
	<input type="hidden" name="hidHBunruiCd"       value="<%= agstrHBunruiCd%>">
	<input type="hidden" name="hidHacchuDay"       value="<%= agstrHacchuDay%>">
	<input type="hidden" name="hidTenpoHonbuFlg"   value="<%= agintTenpoHonbuFlg%>">
	<input type="hidden" name="hidSyokiHyoji"      value="<%= agstrDefaultDisp%>">
	<input type="hidden" name="hidZensyuRiyou"     value="<%= agstrZensyuRiyou%>">
	<input type="hidden" name="hidWkTime"          value="<%= agstrWkTime%>">
	<input type="hidden" name="hidIchiranWkTime"   value="<%= Request("hidIchiranWkTime")%>">
	<input type="hidden" name="hidIchiranTime"     value="<%= Request("hidIchiranTime")%>">
	<input type="hidden" name="hidHJyokyoWkTime"   value="<%= Request("hidHJyokyoWkTime")%>">
	<input type="hidden" name="hidBaseDay"         value="<%= apstrDispBaseDay%>">
	<input type="hidden" name="hidShiireCd"        value="<%= agstrShiireCd%>">
	<input type="hidden" name="hidNouhinDay"       value="<%= agstrNouhinDay%>">
	<input type="hidden" name="hidNouhinKbn"       value="<%= apstrNouhinKbn%>">
	<input type="hidden" name="hidHaisoPtn"        value="<%= apstrHaisoCd%>">
	<input type="hidden" name="hidJissaiHacchuDay" value="<%= Request("hidJissaiHacchuDay")%>">
	<input type="hidden" name="hidFlgGhf010"       value="<%= Request("hidFlgGhf010") %>">
	<input type="hidden" name="hidFlgBack"         value="1">
	<input type="hidden" name="selDaibunrui"       value="<%= aglngDaibunruiCd %>">
	<input type="hidden" name="txtSyokuzaiName"    value="<%= agstrSyokuzaiName %>">
	<input type="hidden" name="selShiiresaki"      value="<%= Request("selShiiresaki") %>">
	<input type="hidden" name="selHBunrui"         value="<%= Request("selHBunrui") %>">
</form>
<%'発注状況一覧に戻る%>
<form action="../ghf100/default.asp" method="POST" name="frmBackHacchujokyo" target="_self">
	<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay%>">
	<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd%>">
	<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd%>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= agstrHBunruiCd%>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= agintTenpoHonbuFlg%>">
	<input type="hidden" name="hidWkTime"        value="<%= Request("hidWkTime")%>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= Request("hidZensyuRiyou")%>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji")%>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji")%>">
	<input type="hidden" name="hidPhase"         value="5">
	<input type="hidden" name="hidHaisoPtn"      value="<%= apstrHaisoCd%>">
	<input type="hidden" name="hidNouhinKbn"     value="<%= apstrNouhinKbn%>">
	<input type="hidden" name="hidBaseDay"       value="<%= apstrDispBaseDay%>">
	<input type="hidden" name="hidKamoku"        value="<%= aglngKamokuCd%>">	
</form>
<%'発注条件設定に戻る%>
<form action="../ghf010/default.asp" method="POST" name="frmBackHacchuShitei" target="_self">
</form>
<%
End Sub
%>

<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名		: Sub asKoushinHTML() 
'*  版数		: 001
'*  機能概要	: 更新不可HTML文作成
'*  引数		: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2001/02/28 Ver 001 版数を001とする  by 志藤
'*				: 2007/05/18 Ver 002 締済みのﾒｯｾｰｼﾞ追加(Err:8)  by 山村
'*              : Rev 13.2.25 適正在庫自動発注対応  by tamura
'************************************************************************
	Dim xMsg
	Dim xOnLoad
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F
	Call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆
	
	Select Case apintErr
		Case 0
			xMsg = "締時間をまたいでの発注入力はできません"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 1
			xMsg = "発注データの更新に失敗しました"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 2
			xMsg = "発注データを確かに更新しました"
			xOnLoad = "CommandRedrawNone();KoushinBox();DelWkTime();"
		Case 4
			xMsg = "他ユーザからの更新がありました<br>検索からやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 5
			xMsg = "更新するデータがありませんでした"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 6
			xMsg = "締時間を過ぎています。発注状況一覧よりやり直してください。"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 7
			xMsg = "配送情報が変更されています。発注状況一覧よりやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 8
			xMsg = "一部の食材はすでに締められています<br>検索からやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 97
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 99
			xMsg = "検索データはありませんでした"
			xOnLoad = "CommandRedrawKoushinOK();idStatus.innerText='';"
	End Select
	
	'他ユーザによる更新時、ワークデータ削除
	If (apintErr = 4) Or (apintErr = 8) Then
		xStr = "DELETE FROM WH_発注入力更新 "
		xStr = xStr & "WHERE (SESSIONID = '" & agstrWkID & "') AND (作成日時 = '" & agstrWkTime & "') "
		On Error Resume Next
		objConn.execute(xStr)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "asKoushinHTML(meisaicommon.asp):" & err.Description & "【SQL】" & xStr, "Error", "ghf020")
			err=0
		End If
	End If
	
	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLMeisaiError_iPad(xMsg)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLMeisaiError_iPhone(xMsg)
		Exit Sub
	End If
	'PC
%>
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>&hidAutokbn=<%=agintAutokbn%>&hidJidouHattyuNoPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>&hidAutokbn=<%=agintAutokbn%>&hidJidouHattyuNoPhase=1"
}
//更新前チェック(ダミー)
function ChkKoushin()
{	
	return true;
}
//更新成功したらボックス表示
function KoushinBox(){
	alert("更新されました");
}
function DelWkTime(){
	parent.fraKensaku.document.frmKensaku.hidWkTime.value=''
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<body OnLoad="<%= xOnLoad%>">
<%If apintErr = 99 Then%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
<%Else%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<%End If%>
<tr align="center">
	<td NOWRAP align="center">
		<center>
			<font color="red" ><strong><%= xMsg%><br></strong></font>
		</center>
	</td>
</tr>
</table>
<%If apintErr = 99 Then%>
<form action="javascript:void(0);" method="post" name="frmKoushin" target="fraMeisai">
	<input type="hidden" name="hidPhase"       value="1">
	<input type="hidden" name="frmName"        value="<%= agstrfrmName%>">
	<input type="hidden" name="hidSearchPhase" value="">
	<input type="hidden" name="hidKigyoCd"     value="<%= aglngKigyoCd %>">
	<input type="hidden" name="hidTenpoCd"     value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidBumonCd"     value="<%= aglngBumonCd %>">
	<input type="hidden" name="selShiiresaki"  value="<%= Request("selShiiresaki") %>">
	<input type="hidden" name="hidHacchuDay"   value="<%= agstrHacchuDay %>">
	<input type="hidden" name="hidChkTime"     value="<%= agstrChkTime %>">
	<input type="hidden" name="hidIchiranTime" value="<%= Request("hidIchiranTime")%>">
	<input type="hidden" name="hidWkTime"      value="<%= agstrWkTime %>">
	<input type="hidden" name="hidDispPhase"   value="<%= Request("hidDispPhase")%>">
	<input type="hidden" name="hidJidouHattyuNoPhase"   value="1">
</form>
<%End If%>
</body>
</html>
<%
End Sub
%>

<%
Sub asTimeoutHTML(apintWhich)
'************************************************************************
'*  関数名　　: Sub asTimeoutHTML(apintWhich) 
'*  版数　　　: 001
'*  機能概要　: 仕入先に締時刻が過ぎているものがあった時のHTML文作成
'*  引数　　　: apintWhich 0=読み込み時のエラー, 1=更新時のエラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/28 Ver 001 版数を001とする  by 志藤
'*            : Rev 13.2.25 適正在庫自動発注対応  by tamura
'************************************************************************
	Dim xIdx
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F
	Call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=9&hidAutokbn=<%=agintAutokbn%>&hidJidouHattyuNoPhase=1";
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<body OnLoad="CommandRedrawNone();">
<table width="100%" height="90%" align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP align="center" valign="top">
		<font color="red"><strong>
			<%If CInt(apintWhich) = 1 Then%>
			更新が終了しました。<br>締時間をまたいで入力したので以下の仕入先は更新できませんでした。
			<%Else%>
			以下の仕入先は締時間をまたいで入力したので発注入力できませんでした。
			<%End If%>
		</strong></font><br>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="330px" height="20px" nowrap align="left">
				<font color="white">仕入先名</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="20px" nowrap align="left">
				<font color="white">締時間</font>
			</td>
		</tr>
		<%For xIdx = 0 To ubound(agstrHyojiTbl,2)%>
		<tr>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="20px" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(1, xIdx)) %>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="20px" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(2, xIdx)) %>
			</td>
		</tr>
		<%Next%>
		</table>
		<p>
		<center>
			<input type="button" value="発注条件指定に戻る" style="height:25px; width:130px;" onclick="document.frmHacchujokyo.submit();">
		</center>
	</td>
</tr>
</table>
<!--発注条件指定に戻る-->
<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asHTMLMeisai_PC()
'************************************************************************
'*  関数名　　: Sub asHTMLMeisai_PC() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML文作成(PC向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*			  : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*			  : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*          　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	Dim xRow
	Dim xNextTab
	Dim xDispCol
	Dim xTemp
	Dim xCount
	Dim xName
	Dim xWidth

	Dim xIdx
	Dim xIdx_Bumon
	Dim xHatyuRyo
	Dim xSumisu
	Dim xZenBumonCD
	
	Dim xHachuho
	
	Const CON_COUNT = 26		'項目の定数の最大値
	Dim xDispOrder(27)'＝xDispOrder(CON_COUNT+1)
	For xDispCol = 0 To CON_COUNT
		xDispOrder(xDispCol)=-1
	Next
	
	'摘要の設定ができる食材がある場合、項目の表示あり
	xDispOrder(Request("hidCON_TEKIYO"))=G_CON_TEKIYO						'摘要
	xCount = 0
	For xRow = 0 To UBound(agstrHyojiTbl,2)
		If CStr(agstrHyojiTbl(G_CON_TEKIYOKBN,xRow)) <> "0" Then
			xCount = xCount + 1
		End If
	Next
	If xCount = 0 Then
		xDispOrder(Request("hidCON_TEKIYO"))=-1
	End If
	
	xDispOrder(Request("hidCON_SYOKUNM")) = G_CON_SYOKUNM					'食材名称
	If Request("hidMenuHyoji") = "1" Then
		xDispOrder(Request("hidCON_MENUSU")) = G_CON_MENUSU					'ﾒﾆｭｰ分
	End If
	If (Request("hidMenuHyoji") = "1") Or (CInt(agintAutokbn) <> 0) Then
		'ﾒﾆｭｰ分 or 自動発注分表示有り
		xDispOrder(Request("hidCON_TANKATANI")) = G_CON_TANKATANI			'単価単位
	End If
	xDispOrder(Request("hidCON_SU"))        = G_CON_SU						'発注数量
	xDispOrder(Request("hidCON_SUMISU"))    = G_CON_SUMISU					'発注済量
	xDispOrder(Request("hidCON_HACHUTANI")) = G_CON_HACHUTANI				'発注単位
	xDispOrder(Request("hidCON_IRISU"))     = G_CON_IRISU					'入数
	xDispOrder(Request("hidCON_NOUHIN"))    = G_CON_NOUHIN					'納品日
	If CInt(agintAutokbn) <> 0 Then
		'自動発注
		xDispOrder(Request("hidCON_AUTOSU"))    = G_CON_AUTOSU				'自動計算分
		xDispOrder(Request("hidCON_HACHUHO"))   = G_CON_HACHUHO				'発注方法
		xDispOrder(Request("hidCON_ZAIKO"))     = G_CON_ZAIKO				'在庫数（適正在庫では、棚卸数）
		xDispOrder(Request("hidCON_HACHUTEN"))  = G_CON_HACHUTEN			'発注点
		xDispOrder(Request("hidCON_TEIRYO"))    = G_CON_TEIRYO				'定量数
		xDispOrder(Request("hidCON_TEKISEI"))   = G_CON_TEKISEI				'適正在庫
		xDispOrder(Request("hidCON_ANZEN"))     = G_CON_ANZEN				'安全在庫
		xDispOrder(Request("hidCON_HANEIDATE")) = G_CON_HANEIDATE			'反映期限
	End If
	xDispOrder(Request("hidCON_TANKA"))    = G_CON_TANKA					'単価
	xDispOrder(Request("hidCON_KINGAKU"))  = G_CON_KINGAKU					'金額
	xDispOrder(Request("hidCON_ZENWEEK"))  = G_CON_ZENWEEK					'前週実績
	xDispOrder(Request("hidCON_ZENDATE"))  = G_CON_ZENDATE					'前回発注日
	xDispOrder(Request("hidCON_ZENSU"))    = G_CON_ZENSU					'前回実績
	xDispOrder(Request("hidCON_SHIIRENM")) = G_CON_SHIIRENM					'仕入先名
	xDispOrder(Request("hidCON_DAINM"))    = G_CON_DAINM					'大分類名
	xDispOrder(Request("hidCON_SYOKUCD"))  = G_CON_SYOKUCD					'食材ｺｰﾄﾞ
	
	If afIsZenBumon() Then
	'複数部門入力の場合%>
		<script Language="JavaScript">
		<!--
		//更新前チェック
		function ChkKoushin()
		{	
			var idx;
			var jArrBumonCD
			var jBumonCD_Idx
			
			var jZumiRyo
			var jIrisu
			var jTanka
			var jHacchuRyo
			var jDiv
			var jKingaku

			//全部門コードを配列にして取得(部門分ループ用)
			jArrBumonCD = parent.fraMeisai.document.frmKoushin.elements['hidZenBumonCD'].value.split(",");
			
			//食材毎にループ
			for (idx=0; idx<<% = xRow %>; idx++){
				//入数
				jIrisu = parent.fraMeisai.document.frmKoushin.elements['hidIrisu'+idx].value;
				//単価
				jTanka = parent.fraMeisai.document.frmKoushin.elements['hidTanka'+idx].value;
			
				//部門毎にループ
				for (jBumonCD_Idx=0; jBumonCD_Idx < jArrBumonCD.length ; jBumonCD_Idx++){
					//発注済量
					jZumiRyo = parent.fraMeisai.document.frmKoushin.elements['hidSumisu'+idx+'['+jBumonCD_Idx+']'].value;
					//発注量
					jHacchuRyo = parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx+'['+jBumonCD_Idx+']'];
					//部門金額
					jDiv = parent.fraMeisai.document.frmKoushin.elements['hidBumonKingaku'+idx+'['+jBumonCD_Idx+']'];

					//発注量桁等チェック
					<% csIsNumeric2 "parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx+'['+jBumonCD_Idx+']']","7","1" %>
					if (parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx+'['+jBumonCD_Idx+']'].value<0){
						alert("発注量はマイナス入力できません");
						parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx+'['+jBumonCD_Idx+']'].focus();
						return false;
					}
					
					//金額計算
					jKingaku = KingakuKeisan(jZumiRyo,jIrisu,jTanka,jHacchuRyo,jDiv);
					
					//金額桁チェック
					if (jKingaku > 9999999){
						alert("金額桁数が制限を超えています");
						parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx+'['+jBumonCD_Idx+']'].focus();
						return false;
					}
				}
			}
			return true;
			parent.fraTitle.HacchuHyoji.innerHTML ='';
		}
		
		//食材毎の全部門の発注量の合計を求める
		function SumHacchuryo(jMaxIndex,jRowIndex){
			var idx;
			var jTempSumHacchuryo
			var jTempHacchuryo
			
			jTempSumHacchuryo = 0;
			for (idx=0; idx < jMaxIndex; idx++){
				jTempHacchuryo = parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+jRowIndex+'['+ idx +']'].value;
				if (jTempHacchuryo != "" && !isNaN(jTempHacchuryo)){
					jTempSumHacchuryo += parseFloat(parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+jRowIndex+'['+ idx +']'].value);
				}
			}
			
			//四捨五入
			jTempSumHacchuryo = Math.round(jTempSumHacchuryo*10)/10;
			
			parent.fraMeisai.document.frmKoushin.elements['hidHacchuryo_Sum'+jRowIndex].value = jTempSumHacchuryo;
			
			//発注量表示
			if (jTempSumHacchuryo == 0){
				parent.fraMeisai.document.getElementById('tdHacchuryo_Sum'+jRowIndex).innerHTML = "　";
			}else{
				parent.fraMeisai.document.getElementById('tdHacchuryo_Sum'+jRowIndex).innerHTML = jTempSumHacchuryo;
			}
		}

		//食材毎の全部門の発注量の合計をセットする
		function SetHacchuryo_Sum(){
			//食材毎にループ
			for (idx=0; idx<<% = xRow %>; idx++){
				//フォーカス移動でblurイベントを発生させる
				document.frmKoushin.elements['txtHacchuryo'+idx+'[0]'].focus();
			}
			//該当ページに食材が１つだった時、blurを発生させる為に
			document.frmKoushin.elements['txtHacchuryo0[0]'].blur();
			
			//一番左上にセットフォーカス
			document.frmKoushin.elements['txtHacchuryo0[0]'].focus();
		}
		//-->
		</script>

<%  Else
	'複数部門入力でない場合%>
		<script Language="JavaScript">
		<!--
		//更新前チェック
		function ChkKoushin()
		{	
			var idx;
			for (idx=0; idx<<% = xRow %>; idx++){
				//発注量桁等チェック
				<% csIsNumeric2 "parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx]","7","1" %>
				if (parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx].value<0){
					alert("発注量はマイナス入力できません");
					parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx].focus();
					return false;
				}
				//金額桁チェック
				if (parent.fraMeisai.document.frmKoushin.elements['hidKingaku'+idx].value > 9999999){
					alert("金額桁数が制限を超えています");
					parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo'+idx].focus();
					return false;
				}
			}
			return true;
			parent.fraTitle.HacchuHyoji.innerHTML ='';
		}
		//-->
		</script>
<%  End If%>

<script Language="JavaScript">
<!--
function ajDispMoney(xZumiRyo, xIrisu, xTanka, xHacchuRyo, xDiv)
{
	var jMoney;
	jMoney=KingakuKeisan(xZumiRyo, xIrisu, xTanka, xHacchuRyo, xDiv);
	return jMoney;
}

//金額計算
function KingakuKeisan(xZumiRyo, xIrisu, xTanka, xHacchuRyo, xDiv)
{
	var xValue=xHacchuRyo.value;
	var xFugou;
	var xDotChk=0;
	
	if(xValue == ""){xValue="0";}
	// 半角全角スペースを削除
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	// 先頭に符号があるなら一時退避させる
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	// 先頭が"."なら0を先頭に加える
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			return ("0");
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return ("0");
		}
	}
	if (xFugou=="-"){
		xValue = xFugou + xValue;
	}else{
		xValue = xValue;
	}
	
	if (xIrisu==""){
		return ("0");
	}
	if (xTanka==""){
		return ("0");
	}
	
	xFugou = csRoundNumber(xIrisu * xTanka * xValue + xIrisu * xTanka * xZumiRyo, 1, 1)
	<%If CInt(Request("hidCON_KINGAKU")) <> CON_COUNT Then%>
	xDiv.innerText = xFugou;
	<%End If%>
	return (xFugou);
}

function setWkTime(){
	if (document.frmKoushin.hidWkTime.value!="")
	{parent.fraKensaku.document.frmKensaku.hidWkTime.value=document.frmKoushin.hidWkTime.value;}
}

//-->
</script>
<%Call csRoundNumber %>
<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px; left:5px;">
	<table BORDER="0">
	<tr height="25px">
		<td></td>
	</tr>
	</table>
	<table align="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<%'***** ヘッダ行 *****%>
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="20px">
		<%
		For xDispCol = 0 To CON_COUNT-1
			xName = ""
			xWidth = ""
			Select case int(xDispOrder(xDispCol))
				Case G_CON_TEKIYO
					xName = "摘要"
					xWidth = "40px"
				Case G_CON_SYOKUNM
					xName = "食材名&nbsp;【規格】"
					xWidth = "300px"
				Case G_CON_MENUSU
					xName = "ﾒﾆｭｰ分"
					xWidth = "60px"
				Case G_CON_AUTOSU
					xName = "自動計算分"
					xWidth = "67px"
				Case G_CON_TANKATANI
					xName = "単位"
					xWidth = "60px"
				Case G_CON_SU
					xName = "発注量"
					xWidth = "70px"
				Case G_CON_SUMISU
					xName = "発注済量"
					xWidth = "60px"
				Case G_CON_HACHUTANI
					xName = "発注単位"
					xWidth = "60px"
				Case G_CON_IRISU
					xName = "入数"
					xWidth = "40px"
				Case G_CON_NOUHIN
					xName = "納品日"
					xWidth = "45px"
				Case G_CON_HACHUHO
					xName = "発注方法"
					xWidth = "75px"
				Case G_CON_ZAIKO
					xName = "棚卸数"
					xWidth = "60px"
				Case G_CON_HACHUTEN
					xName = "発注点"
					xWidth = "60px"
				Case G_CON_TEIRYO
					xName = "定量数"
					xWidth = "70px"
				Case G_CON_TEKISEI
					xName = "適正在庫"
					xWidth = "70px"
				Case G_CON_ANZEN
					xName = "安全在庫"
					xWidth = "70px"
				Case G_CON_HANEIDATE
					xName = "反映期限"
					xWidth = "70px"
				Case G_CON_TANKA
					xName = "単価"
					xWidth = "60px"
				Case G_CON_KINGAKU
					xName = "金額"
					xWidth = "60px"
				Case G_CON_ZENWEEK
					xName = "前週実績"
					xWidth = "60px"
				Case G_CON_ZENDATE
					xName = "前回発注日"
					xWidth = "75px"
				Case G_CON_ZENSU
					xName = "前回実績"
					xWidth = "60px"
				Case G_CON_SHIIRENM
					xName = "仕入先名"
					xWidth = "120px"
				Case G_CON_DAINM
					xName = "大分類名"
					xWidth = "80px"
				Case G_CON_SYOKUCD
					xName = "食材ｺｰﾄﾞ"
					xWidth = "95px"
			End Select
				
			If xName <> "" Then
				'発注数量かつ複数部門入力の場合、全ての部門(10部門以下)を表示する
				If int(xDispOrder(xDispCol)) = G_CON_SU And afIsZenBumon() Then
					'部門を取得
					Dim xArrBumon()
					If Not afGetBumon(xArrBumon) Then
						Exit Sub
					End If
					
%>					<!--全部門の発注数合計-->
					<td width="<%= xWidth%>" nowrap align="center">
						<font color="white">発注量</font>
					</td>
<%
					'取得部門数分繰り返し
					For xIdx = 0 To UBound(xArrBumon,2)
						xName = xArrBumon(1,xIdx)
						
						If Len(xZenBumonCD) Then
							xZenBumonCD = xZenBumonCD & ","
						End If
						xZenBumonCD = xZenBumonCD & xArrBumon(0,xIdx)
%>
						<td width="<%= xWidth%>" nowrap align="center">
							<font color="white"><%= xName%></font>
						</td>
<%					Next
				Else
%>
					<td width="<%= xWidth%>" nowrap align="center">
						<font color="white"><%= xName%></font>
					</td>
<%
				End If
			End If
		Next
		%>
	</tr>
	<%'***** 明細行 *****%>
	<%For xRow = 0 To UBound(agstrHyojiTbl,2)%>
	<%If xRow Mod 2 = 0 Then%>
	<tr bgcolor="<%= ORDER_TABLE_FIELD%>" height="12px" onclick="window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(G_CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(G_CON_SHIIRENM,xRow)%>';">
	<%Else%>
	<tr bgcolor="<%= PURCHASE_TABLE_SYUKKA%>" height="12px" onclick="window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(G_CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(G_CON_SHIIRENM,xRow)%>';">
	<%End If%>
	
	<%'発注方法セット%>
	<%if isnull(agstrHyojiTbl(G_CON_HACHUHO,xRow)) then%>
		<% xHachuho = "-1" %>
	<%else%>
		<% xHachuho = agstrHyojiTbl(G_CON_HACHUHO,xRow) %>
	<%end if%>
	
		<%For xDispCol=0 To CON_COUNT-1%>
		<%Select case int(xDispOrder(xDispCol))%>
		<%Case G_CON_TEKIYO%>
		<td align="center" NOWRAP><%=cfSetSpace(agstrHyojiTbl(G_CON_TEKIYO,xRow))%></td>
		<%Case G_CON_SYOKUNM%>
		<td NOWRAP>
			<%if agstrHyojiTbl(G_CON_KIKAKUNM,xRow) = "" or Isnull(agstrHyojiTbl(G_CON_KIKAKUNM,xRow)) then %>
				<%if CStr(agstrHyojiTbl(G_CON_TEKIYOKBN,xRow)) <> "0" then %>
				<a href="javascript:parent.fraTitle.asOpenWin('<%=agstrWkTime%>','<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>');"><%=cfSetSpace(agstrHyojiTbl(G_CON_SYOKUNM,xRow))%></a>
				<%else%>
				<%=cfSetSpace(agstrHyojiTbl(G_CON_SYOKUNM,xRow))%>
				<%end if%>
			<%else%>
				<%if CStr(agstrHyojiTbl(G_CON_TEKIYOKBN,xRow)) <> "0" then %>
				<a href="javascript:parent.fraTitle.asOpenWin('<%=agstrWkTime%>','<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>');"><%=agstrHyojiTbl(G_CON_SYOKUNM,xRow) & "【" & agstrHyojiTbl(G_CON_KIKAKUNM,xRow) & "】"%></a>
				<%else%>
				<%=agstrHyojiTbl(G_CON_SYOKUNM,xRow) & "【" & agstrHyojiTbl(G_CON_KIKAKUNM,xRow) & "】"%>
				<%end if%>
			<%end if%>
		</td>
		<%Case G_CON_MENUSU%>
		<td align="right" NOWRAP><%=cfSetSpace(agstrHyojiTbl(G_CON_MENUSU,xRow))%></td>
		<%Case G_CON_AUTOSU%>
		<td align=right NOWRAP>
			<%if xHachuho = "-1" or xHachuho = "0" then%>
				&nbsp;
			<%else%>
				<%if ccur(agstrHyojiTbl(G_CON_AUTOSU,xRow)) > 0 then%>
					<%=cfSetSpace(agstrHyojiTbl(G_CON_AUTOSU,xRow))%>
				<%else%>
					&nbsp;
				<%end if%>
			<%end if%>		
		</td>
		<%Case G_CON_TANKATANI%>
		<td align=center NOWRAP><%=cfSetSpace(agstrHyojiTbl(G_CON_TANKATANI,xRow))%></td>
		<%Case G_CON_SU
			If afIsZenBumon() Then
			'複数部門入力の場合
%>				<!--全部門の発注数合計-->
				<td align=right NOWRAP id=tdHacchuryo_Sum<%=xRow%>><%=cfSetSpace("")%></td>
<%
				'取得部門数分繰り返し
				For xIdx = 0 To UBound(xArrBumon,2)
					xHatyuRyo = ""
					xSumisu = 0
					For xIdx_Bumon = 0 To Ubound(agstrZenBumonTbl,2)
						'食材CDと部門CDが等しい場合、発注量をセットする
						If (agstrHyojiTbl(G_CON_SYOKUCD,xRow) = agstrZenBumonTbl(1,xIdx_Bumon)) And (Cint(xArrBumon(0,xIdx)) = Cint(agstrZenBumonTbl(0,xIdx_Bumon))) Then
							xHatyuRyo = agstrZenBumonTbl(2,xIdx_Bumon)
							xSumisu = agstrZenBumonTbl(3,xIdx_Bumon)%>
						  <%Exit For
						End If
					Next
				
					'発注量が０の時は表示しない
					if cstr(xHatyuRyo) = "0" then
						xHatyuRyo = ""
					end if 
					
					'最終行かつ最終部門の場合、次フォーカスフォームを設定
					if xRow = ubound(agstrHyojiTbl,2) and xIdx = UBound(xArrBumon,2) then
						select case agstrHyojiResult
						case BUTTON_NONE
						'ボタン無し
							xNextTab="frmKoushin.elements['txtHacchuryo0[0]'].focus();"
						case BUTTON_NEXT
						'次へボタン
							xNextTab="frmKoushin.btnNext.focus();"
						case BUTTON_BACK
						'前へボタン
							xNextTab="frmKoushin.btnBack.focus();"
						case BUTTON_BOTH
						'両ボタン
							xNextTab="frmKoushin.btnNext.focus();"
						end select
					else
						if xIdx = UBound(xArrBumon,2) then
							xNextTab = "frmKoushin.elements['txtHacchuryo" & xRow+1 & "[0]'].focus();"
						else
							xNextTab = "frmKoushin.elements['txtHacchuryo" & xRow & "[" & xIdx+1 & "]'].focus();"
						end if
					end if
					%>
					<td nowrap>
						<input type="text" name="txtHacchuryo<%=xRow%>[<%=xIdx%>]" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 70px;text-align:right"
						       value="<% = xHatyuRyo %>" maxlength=9 onkeydown="KakuninOn();"  
						       onFocus="this.select();parent.fraMeisai.document.frmKoushin.elements['txtHacchuryo<%=xRow%>[<%=xIdx%>]'].focus();
						                window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(G_CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(G_CON_SHIIRENM,xRow)%>';"
							<%If CInt(Request("hidCON_KINGAKU"))=CON_COUNT Then%>
							onblur="SumHacchuryo(<%=UBound(xArrBumon,2)+1%>,<%=xRow%>);document.frmKoushin.hidKingaku<% = xRow %>.value=KingakuKeisan(<%=agstrHyojiTbl(G_CON_SUMISU,xRow)%>,<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>,<%=agstrHyojiTbl(G_CON_TANKA,xRow)%>,hidHacchuryo_Sum<%=xRow%>);"
							<%Else%>
							onblur="SumHacchuryo(<%=UBound(xArrBumon,2)+1%>,<%=xRow%>);document.frmKoushin.hidKingaku<% = xRow %>.value=ajDispMoney(<%=agstrHyojiTbl(G_CON_SUMISU,xRow)%>,<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>,<%=agstrHyojiTbl(G_CON_TANKA,xRow)%>,hidHacchuryo_Sum<%=xRow%>,divKingaku<%=xRow%>);"
							<%End If%>
						   onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}">
						<input type="hidden" name="hidBumonKingaku<%=xRow%>[<%=xIdx%>]" value="0">
						<input type="hidden" name="hidSumisu<%=xRow%>[<%=xIdx%>]" value="<%=xSumisu%>">
					</td>
			 <% Next %>
				<input type="hidden" name="hidSyokuzaiCd<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow) %>">
				<input type="hidden" name="hidNouhinbi<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_NOUHIN,xRow) %>">
				<input type="hidden" name="hidKingaku<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_KINGAKU,xRow) %>">
				<input type="hidden" name="hidHacchuryo_Sum<%=xRow%>" value="0">
				<input type="hidden" name="hidTanka<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_TANKA,xRow) %>">
				<input type="hidden" name="hidIrisu<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>">
				
		 <% Else %>
			<!--複数部門入力でない場合-->
				<td NOWRAP>
					<%
					'発注量が０の時は表示しない
					if cstr(agstrHyojiTbl(G_CON_SU,xRow)) = "0" then
						agstrHyojiTbl(G_CON_SU,xRow) = ""
					end if
					'最終行の場合、次フォーカスフォームを設定
					if xRow=ubound(agstrHyojiTbl,2) then
						select case agstrHyojiResult
						case BUTTON_NONE
						'ボタン無し
							xNextTab="frmKoushin.txtHacchuryo0.focus();"
						case BUTTON_NEXT
						'次へボタン
							xNextTab="frmKoushin.btnNext.focus();"
						case BUTTON_BACK
						'前へボタン
							xNextTab="frmKoushin.btnBack.focus();"
						case BUTTON_BOTH
						'両ボタン
							xNextTab="frmKoushin.btnNext.focus();"
						end select
					else
						xNextTab="frmKoushin.txtHacchuryo" & xRow+1 & ".focus();"
					end if
					%>
					<input type="text" name="txtHacchuryo<% = xRow %>" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 70px;text-align:right"
				           value="<% = agstrHyojiTbl(G_CON_SU,xRow) %>" maxlength=9 onkeydown="KakuninOn();"  
				           onFocus="this.select();parent.fraMeisai.document.frmKoushin.txtHacchuryo<% = xRow %>.focus();
				                    window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(G_CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(G_CON_SHIIRENM,xRow)%>';"
						   <%If CInt(Request("hidCON_KINGAKU"))=CON_COUNT Then%>
						   onblur="document.frmKoushin.hidKingaku<% = xRow %>.value=KingakuKeisan(<%=agstrHyojiTbl(G_CON_SUMISU,xRow)%>,<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>,<%=agstrHyojiTbl(G_CON_TANKA,xRow)%>,txtHacchuryo<%=xRow%>);"
						   <%Else%>
						   onblur="document.frmKoushin.hidKingaku<% = xRow %>.value=ajDispMoney(<%=agstrHyojiTbl(G_CON_SUMISU,xRow)%>,<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>,<%=agstrHyojiTbl(G_CON_TANKA,xRow)%>,txtHacchuryo<%=xRow%>,divKingaku<%=xRow%>);"
						   <%End If%>
						   onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}">
					<input type="hidden" name="hidSyokuzaiCd<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow) %>">
					<input type="hidden" name="hidNouhinbi<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_NOUHIN,xRow) %>">
					<input type="hidden" name="hidKingaku<%=xRow%>" value="<%=agstrHyojiTbl(G_CON_KINGAKU,xRow) %>">
				</td>
		 <% End If %>
		<%Case G_CON_SUMISU
			xTemp = agstrHyojiTbl(G_CON_SUMISU,xRow)
			if cstr(xTemp) = "0" then
			'発注済量が０の時は表示しない
				xTemp = ""
			end if
		%>
		<td align=right NOWRAP><% = cfSetSpace(xTemp) %></td>
		<%Case G_CON_HACHUTANI%>
		<td align=center NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_HACHUTANI,xRow)) %></td>
		<%Case G_CON_IRISU%>
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_IRISU,xRow)) %></td>
		<%Case G_CON_NOUHIN%>
		<td NOWRAP><% = cfSetSpace(right(agstrHyojiTbl(G_CON_NOUHIN,xRow),5)) %></td>
		<%Case G_CON_HACHUHO
			select case agstrHyojiTbl(G_CON_HACHUHO,xRow)
			case "0"
				agstrHyojiTbl(G_CON_HACHUHO,xRow) = "対象外"
			case "3"
				agstrHyojiTbl(G_CON_HACHUHO,xRow) = "適正(発注点)"
			case "4"
				agstrHyojiTbl(G_CON_HACHUHO,xRow) = "定量(発注点)"
			case else
				agstrHyojiTbl(G_CON_HACHUHO,xRow) = ""
			end select
		%>
		<td align=center NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_HACHUHO,xRow)) %></td>
		<%Case G_CON_ZAIKO%>		
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_ZAIKO,xRow)) %></td>
		<%Case G_CON_HACHUTEN%>
		<td align=right NOWRAP>
			<%if xHachuho = "-1" or xHachuho = "0" then%>
				&nbsp;
			<%else%>
				<% = cfSetSpace(agstrHyojiTbl(G_CON_HACHUTEN,xRow)) %>
			<%end if %>
		</td>
		<%Case G_CON_TEIRYO%>
		<td align=right NOWRAP>		
			<%if xHachuho <> "4" then%>
				&nbsp;
			<%else%>
				<% = cfSetSpace(agstrHyojiTbl(G_CON_TEIRYO,xRow)) %>
			<%end if %>
		</td>		
		<%Case G_CON_TEKISEI%>
		<td align=right NOWRAP>	
			<%if xHachuho <> "3" then%>
				&nbsp;
			<%else%>
				<% = cfSetSpace(agstrHyojiTbl(G_CON_TEKISEI,xRow)) %>
			<%end if %>
		</td>
		<%Case G_CON_ANZEN%>
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_ANZEN,xRow)) %></td>
		<%Case G_CON_HANEIDATE%>
		<td align=left NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_HANEIDATE,xRow)) %></td>
		<%Case G_CON_TANKA%>
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_TANKA,xRow)) %></td>
		<%Case G_CON_KINGAKU%>
		<td align=right NOWRAP id=divKingaku<%=xRow%>><% = cfSetSpace(agstrHyojiTbl(G_CON_KINGAKU,xRow)) %></td>
		<%Case G_CON_ZENWEEK%>
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_ZENWEEK,xRow)) %></td>
		<%Case G_CON_ZENDATE%>
		<td align=center NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_ZENDATE,xRow)) %></td>
		<%Case G_CON_ZENSU%>
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_ZENSU,xRow)) %></td>
		<%Case G_CON_SHIIRENM%>
		<td NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_SHIIRENM,xRow)) %></td>
		<%Case G_CON_DAINM%>
		<td NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_DAINM,xRow)) %></td>
		<%Case G_CON_SYOKUCD%>
		<td align=right NOWRAP><% = cfSetSpace(agstrHyojiTbl(G_CON_SYOKUCD,xRow)) %></td>
		<%End Select%>
		<%Next%>
	</tr>
	<%Next%>
	</table>
</div>
<%
'******* hiddenで持っていくデータ ****************************************************************************************
'フェイズ,発注締時刻,件数,企業CD,店舗CD,部門CD,発注日,レコードナンバー,店舗起動or本部起動,発注分類CD(コマンドボタン用)
'各行の発注数量,各行の納品日,各行の仕入先CD,ID(更新用),更新チェック時間
'*************************************************************************************************************************
%>
<input type="hidden" name="hidPhase"          value="1">
<input type="hidden" name="hidKensu"          value="<%= xRow %>">
<input type="hidden" name="hidKigyoCd"        value="<%= aglngKigyoCd %>">
<input type="hidden" name="hidTenpoCd"        value="<%= aglngTenpoCd %>">
<input type="hidden" name="hidBumonCd"        value="<%= aglngBumonCd %>">
<input type="hidden" name="hidKamokuCd"       value="<%= aglngKamokuCd %>">
<input type="hidden" name="hidHacchuDay"      value="<%= agstrHacchuDay %>">
<input type="hidden" name="hidRecNum"         value="<%= aglngRecNum %>">
<input type="hidden" name="hidTenpoHonbuFlg"  value="<%= Request("hidTenpoHonbuFlg") %>">
<input type="hidden" name="selHBunrui"        value="<%= agstrHBunruiCd %>">
<input type="hidden" name="selShiiresaki"     value="<%= Request("selShiiresaki") %>">
<input type="hidden" name="hidWhereFlg"       value="<%= agstrHaisoKbn %>">
<input type="hidden" name="selDaibunrui"      value="<%= aglngDaibunruiCd %>">
<input type="hidden" name="txtSyokuzaiName"   value="<%= agstrSyokuzaiName %>">
<input type="hidden" name="hidChkTime"        value="<%= agstrChkTime %>">
<input type="hidden" name="hidWkTime"         value="<%= agstrWkTime %>">
<input type="hidden" name="hidHJyokyoWkTime"  value="<%= Request("hidHJyokyoWkTime")%>">
<input type="hidden" name="hidZensyuRiyou"    value="<%= agstrZensyuRiyou %>">
<input type="hidden" name="hidMenuHyoji"      value="<%= Request("hidMenuHyoji") %>">
<input type="hidden" name="hidZumiKensaku"    value="<%= Request("hidZumiKensaku") %>">
<input type="hidden" name="selKensu"          value="<%= Request("selKensu")%>">
<input type="hidden" name="hidJkbn"           value="<%= agintAutokbn%>">
<input type="hidden" name="hidIchiranTime"    value="<%= Request("hidIchiranTime")%>">
<input type="hidden" name="hidIchiranWkTime"  value="<%= Request("hidIchiranWkTime") %>">
<input type="hidden" name="hidSyokiHyoji"     value="<%= Request("hidSyokiHyoji") %>">
<input type="hidden" name="hidSearchPhase"    value="">
<input type="hidden" name="hidDispPhase"      value="<%= Request("hidDispPhase")%>">
<input type="hidden" name="hidDispJisseki"    value="<%= agstrTitleHyojiFlg%>">
<input type="hidden" name="hidBaseDay"        value="<%= Request("hidBaseDay")%>">
<input type="hidden" name="hidNouhinKbn"      value="<%= Request("hidNouhinKbn")%>">
<input type="hidden" name="hidHaisoPtn"       value="<%= Request("hidHaisoPtn")%>">
<input type="hidden" name="hidTitleHyoujiFlg" value="<%= agstrTitleHyojiFlg%>">
<input type="hidden" name="frmName"           value="<%= agstrfrmName%>">
<input type="hidden" name="hidCON_TEKIYO"     value="<%= Request("hidCON_TEKIYO")%>">
<input type="hidden" name="hidCON_SYOKUNM"    value="<%= Request("hidCON_SYOKUNM")%>">
<input type="hidden" name="hidCON_MENUSU"     value="<%= Request("hidCON_MENUSU")%>">
<input type="hidden" name="hidCON_AUTOSU"     value="<%= Request("hidCON_AUTOSU")%>">
<input type="hidden" name="hidCON_TANKATANI"  value="<%= Request("hidCON_TANKATANI")%>">
<input type="hidden" name="hidCON_SU"         value="<%= Request("hidCON_SU")%>">
<input type="hidden" name="hidCON_SUMISU"     value="<%= Request("hidCON_SUMISU")%>">
<input type="hidden" name="hidCON_HACHUTANI"  value="<%= Request("hidCON_HACHUTANI")%>">
<input type="hidden" name="hidCON_IRISU"      value="<%= Request("hidCON_IRISU")%>">
<input type="hidden" name="hidCON_NOUHIN"     value="<%= Request("hidCON_NOUHIN")%>">
<input type="hidden" name="hidCON_HACHUHO"    value="<%= Request("hidCON_HACHUHO")%>">
<input type="hidden" name="hidCON_ZAIKO"      value="<%= Request("hidCON_ZAIKO")%>">
<input type="hidden" name="hidCON_HACHUTEN"   value="<%= Request("hidCON_HACHUTEN")%>">
<input type="hidden" name="hidCON_TEIRYO"     value="<%= Request("hidCON_TEIRYO")%>">
<input type="hidden" name="hidCON_TEKISEI"    value="<%= Request("hidCON_TEKISEI")%>">
<input type="hidden" name="hidCON_ANZEN"      value="<%= Request("hidCON_ANZEN")%>">
<input type="hidden" name="hidCON_HANEIDATE"  value="<%= Request("hidCON_HANEIDATE")%>">
<input type="hidden" name="hidCON_TANKA"      value="<%= Request("hidCON_TANKA")%>">
<input type="hidden" name="hidCON_KINGAKU"    value="<%= Request("hidCON_KINGAKU")%>">
<input type="hidden" name="hidCON_ZENWEEK"    value="<%= Request("hidCON_ZENWEEK")%>">
<input type="hidden" name="hidCON_ZENDATE"    value="<%= Request("hidCON_ZENDATE")%>">
<input type="hidden" name="hidCON_ZENSU"      value="<%= Request("hidCON_ZENSU")%>">
<input type="hidden" name="hidCON_SHIIRENM"   value="<%= Request("hidCON_SHIIRENM")%>">
<input type="hidden" name="hidCON_DAINM"      value="<%= Request("hidCON_DAINM")%>">
<input type="hidden" name="hidCON_SYOKUCD"    value="<%= Request("hidCON_SYOKUCD")%>">
<input type="hidden" name="hidTanaoroshiBi"   value="<%= agstrTanaoroshiDay%>">

<%	'仕入先別発注の時は部門別入力区分を引き継ぐ
	Select Case CInt(agDispPhase)
		Case G_CON_PHASE_SHIIRE,G_CON_PHASE_NOUHIN%>
			<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn")%>">
<%	End Select

	'全部門入力の時は全部門の部門コードを引き継ぐ
	If afIsZenBumon() Then %>
		<input type="hidden" name="hidZenBumonCD" value="<%= xZenBumonCD %>">
<%	End If
End Sub

Sub asHTMLMeisai_iPhone()
'************************************************************************
'*  関数名　　: Sub asHTMLMeisai_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML文作成(iPhone向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xRow
	Dim xTextType		'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
	Dim xHachuho
	
	'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If
%>
<style type="text/css" media="all">
<!--
table.TblFntSize_10 tr td{
	font-size:10pt;
}
-->
</style>

<div id="divFoodMeisaiBody" class="foodMeisaiBody">
	<%For xRow = 0 To UBound(agstrHyojiTbl,2)%>
		<%
		'表示食材名設定
		Dim xFoodName
		xFoodName = cfSetSpace(agstrHyojiTbl(G_CON_SYOKUNM, xRow))
		'　規格が有る場合表示
		If Not ((agstrHyojiTbl(G_CON_KIKAKUNM, xRow) = "") Or Isnull(agstrHyojiTbl(G_CON_KIKAKUNM, xRow))) Then
			xFoodName = xFoodName & "【" & agstrHyojiTbl(G_CON_KIKAKUNM, xRow) & "】"
		End If
		'インデックス
		Dim index
		Dim index2
		index  = Right("000" & CStr(xRow), 3)
		index2 = Right("000" & CStr(xRow+1), 3)
		'発注数量
		Dim xAmount
		xAmount = CStr(agstrHyojiTbl(G_CON_SU,xRow))
		If xAmount = "0" Then
				xAmount = ""
		End If
		%>
		<%'発注方法セット%>
		<%if isnull(agstrHyojiTbl(G_CON_HACHUHO,xRow)) then%>
			<% xHachuho = "-1" %>
		<%else%>
			<% xHachuho = agstrHyojiTbl(G_CON_HACHUHO,xRow) %>
		<%end if%>
	<a id="anchor_<%= index2%>"></a>
	<div id="divFoodMeisai_<%=index%>" class="foodMeisai">
		<table class="tbl_radius tbl_shadow tbl_foodmeisai" style="width:97%;">
		<tr style="height:26px;">
		    <td width="35px" align="center">
		        <button class="disabledSwitchBtn" onclick="afFoodDetailToggle('<%=index%>');">
		            <font id="fontDispSwitch_<%=index%>">▼</font>
		        </button>
		    </td>
		    <td align="left">
		        <font style="font-size:10pt; font-weight:bolder;">
					<%= xFoodName%>
					<%'　入り数が1以外の場合表示%>
					<%If (cfSetSpace(agstrHyojiTbl(G_CON_IRISU, xRow)) <> "1") Then%>
					<font color="blue">(入数:<%= cfSetSpace(agstrHyojiTbl(G_CON_IRISU, xRow))%>)</font>
					<%End If%>
				</font>
		    </td>
		    <td width="50px" align="left">
		        <font style="font-size:7.5pt;"><%= cfSetSpace(right(agstrHyojiTbl(G_CON_NOUHIN,xRow),5))%>納品</font>
		    </td>
		</tr>
		<tr>
		    <td colspan="3">
		        <div id="divFoodDetail_<%=index%>" style="display:none;">
		            <table align="center" style="width:90%; margin-bottom:5px;" class="TblFntSize_10">
		            <tr>
		                <td colspan="3"><hr size="1"></td>
		            </tr>
		            <tr>
		                <td width="60px">食材CD</td>
		                <td width="10px">：</td>
		                <td width="*"><%= cfSetSpace(agstrHyojiTbl(G_CON_SYOKUCD, xRow))%></td>
		            </tr>
		            <tr>
		                <td>仕入先名</td>
		                <td>：</td>
		                <td><%= cfSetSpace(agstrHyojiTbl(G_CON_SHIIRENM, xRow))%></td>
		            </tr>
		            <tr>
		                <td>単価</td>
		                <td>：</td>
		                <td><%= cfSetSpace(agstrHyojiTbl(G_CON_TANKA, xRow))%></td>
		            </tr>
			        <%if agstrHyojiTbl(G_CON_ZAIKO, xRow) <> "" then%>
			        <tr>
			            <td>棚卸数</td>
			            <td>：</td>
			            <td><%= cfSetSpace(agstrHyojiTbl(G_CON_ZAIKO, xRow))%>(棚卸日:<%=right(agstrTanaoroshiDay,5)%>)</td>
			        </tr>
			        <%end if%>
					<%if cint(xHachuho) > 0then	'発注方法対象外以外の指定有%>
						<tr>
						    <td>自動計算分</td>
						    <td>：</td>
						    <td><%= cfSetSpace(agstrHyojiTbl(G_CON_AUTOSU, xRow))%></td>
						</tr>
					<%end if %>
					<%if cint(xHachuho) > 0then	'発注方法対象外以外の指定有%>
			        <tr>
			            <td>発注点</td>
			            <td>：</td>
			            <td><%= cfSetSpace(agstrHyojiTbl(G_CON_HACHUTEN, xRow))%></td>
			        </tr>
					<%end if %>
					<%if cint(xHachuho) > 0then	'発注方法対象外以外の指定有%>
						<%select case cint(xHachuho)
							case 3 '発注方法：適正(発注点)%>
							<tr>
							    <td>適正在庫</td>
							    <td>：</td>
							    <td><%= cfSetSpace(agstrHyojiTbl(G_CON_TEKISEI, xRow))%></td>
							</tr>						
						<%	case 4 '発注方法：定量(発注点)%>
							<tr>
							    <td>定量数</td>
							    <td>：</td>
							    <td><%= cfSetSpace(agstrHyojiTbl(G_CON_TEIRYO, xRow))%></td>
							</tr>
						<%end select %>
					<%end if %>
		            <%If CStr(agstrHyojiTbl(G_CON_TEKIYOKBN,xRow)) <> "0" Then%>
			        <tr>
						<td colspan="3">
							<a href="javascript:asOpenTekiyouNyuryoku('<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>');">摘要入力</a>
						</td>
			        </tr>
			        <%End If%>
		            </table>
		        </div>
		    </td>
		</tr>
		</table>
		<table align="center" style="width:97%;">
		<tr>
		    <td width="*" align="center">
		        <%If xRow = 0 Then%>
		        &nbsp;
		        <%Else%>
		        <input type="text" onfocus="this.blur();" style="width:30px; position:relative; left:-300px;"><%'← "次へ"、"前へ"で移動させないためのテキストボックス%>
				<%End If%>
		    </td>
		    <td width="55px" align="left">
				<%If CStr(agstrHyojiTbl(G_CON_SUMISU, xRow)) = "0" Then%>
				&nbsp;
				<%Else%>
		        <table align="center" style="width:100%;">
		        <tr><td align="center"><font size="1px" color="#0000cd">発注済数</font></td></tr>
		        <tr><td align="center"><font size="2px" color="#0000cd"><%= agstrHyojiTbl(G_CON_SUMISU, xRow)%></font></td></tr>
		        </table>
		        <%End If%>
		    </td>
		    <td width="105px" align="center">
		        <input type="<%=xTextType%>" class="txtAmount number" maxlength="9" id="inputFoodAmount_<%=index%>" name="txtHacchuryo<%=xRow%>" value="<%= xAmount%>"
		               onchange="document.frmKoushin.hidKingaku<%=xRow%>.value=asKingakuKeisan(<%=agstrHyojiTbl(G_CON_SUMISU,xRow)%>,<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>,<%=agstrHyojiTbl(G_CON_TANKA,xRow)%>,this.value);"
		               onblur="return false;myScroll.scrollToElement(document.getElementById('anchor_' + '<%=index%>'), '0'); " /><%'← onblur時の移動無効化%>
		    </td>
		    <%If Request("chkBtnDisp") = "1" Then%>
		    <td width="35px" align="left">
		        <font style="font-size:14px;"><%= cfSetSpace(agstrHyojiTbl(G_CON_HACHUTANI, xRow))%></font>
		    </td>
		    <td width="50px">
		        <input type="button" id="inputFoodAmountAdd_<%=index%>" class="btnAmountAdd"   value="＋" />
		    </td>
		    <td width="50px">
		        <input type="button" id="inputFoodAmountMinus_<%=index%>" class="btnAmountMinus" value="－" />
		    </td>
		    <%Else%>
		    <td width="60px" align="left">
		        <font style="font-size:14px;"><%= cfSetSpace(agstrHyojiTbl(G_CON_HACHUTANI, xRow))%></font>
		    </td>
		    <%End If%>
		</tr>
		</table>
		<%'ワーク更新時に利用するデータ%>
		<input type="hidden" id="hidSyokuzaiCd<%=index%>" name="hidSyokuzaiCd<%=xRow%>" value="<%= cfSetSpace(agstrHyojiTbl(G_CON_SYOKUCD, xRow))%>" />
		<input type="hidden" id="hidNouhinbi<%=index%>"   name="hidNouhinbi<%=xRow%>"   value="<%= agstrHyojiTbl(G_CON_NOUHIN,xRow)%>" />
		<input type="hidden" id="hidKingaku<%=index%>"    name="hidKingaku<%=xRow%>"    value="<%= cfSetSpace(agstrHyojiTbl(G_CON_KINGAKU,xRow))%>" />
	</div>
	<%Next%>
	<%'余白%>
	<table align="center" style="height:150px;">
	<tr><td>&nbsp;</td></tr>
	</table>
</div>
<%
'******* hiddenで持っていくデータ ****************************************************************************************
'フェイズ,発注締時刻,件数,企業CD,店舗CD,部門CD,発注日,レコードナンバー,店舗起動or本部起動,発注分類CD(コマンドボタン用)
'各行の発注数量,各行の納品日,各行の仕入先CD,ID(更新用),更新チェック時間
'*************************************************************************************************************************
%>
<input type="hidden" name="hidPhase"          value="1">
<input type="hidden" name="hidKensu"          value="<%= xRow%>">
<input type="hidden" name="hidKigyoCd"        value="<%= aglngKigyoCd %>">
<input type="hidden" name="hidTenpoCd"        value="<%= aglngTenpoCd %>">
<input type="hidden" name="hidBumonCd"        value="<%= aglngBumonCd %>">
<input type="hidden" name="hidKamokuCd"       value="<%= aglngKamokuCd %>">
<input type="hidden" name="hidHacchuDay"      value="<%= agstrHacchuDay %>">
<input type="hidden" name="hidRecNum"         value="<%= aglngRecNum %>">
<input type="hidden" name="hidTenpoHonbuFlg"  value="<%= Request("hidTenpoHonbuFlg") %>">
<input type="hidden" name="selHBunrui"        value="<%= agstrHBunruiCd %>">
<input type="hidden" name="selShiiresaki"     value="<%= Request("selShiiresaki") %>">
<input type="hidden" name="hidWhereFlg"       value="<%= agstrHaisoKbn %>">
<input type="hidden" name="selDaibunrui"      value="<%= aglngDaibunruiCd %>">
<input type="hidden" name="txtSyokuzaiName"   value="<%= agstrSyokuzaiName %>">
<input type="hidden" name="hidChkTime"        value="<%= agstrChkTime %>">
<input type="hidden" name="hidWkTime"         value="<%= agstrWkTime %>">
<input type="hidden" name="hidHJyokyoWkTime"  value="<%= Request("hidHJyokyoWkTime")%>">
<input type="hidden" name="hidZensyuRiyou"    value="<%= agstrZensyuRiyou %>">
<input type="hidden" name="hidMenuHyoji"      value="<%= Request("hidMenuHyoji") %>">
<input type="hidden" name="hidZumiKensaku"    value="<%= Request("hidZumiKensaku") %>">
<input type="hidden" name="selKensu"          value="<%= Request("selKensu")%>">
<input type="hidden" name="hidJkbn"           value="<%= agintAutokbn%>">
<input type="hidden" name="hidIchiranTime"    value="<%= Request("hidIchiranTime")%>">
<input type="hidden" name="hidIchiranWkTime"  value="<%= Request("hidIchiranWkTime") %>">
<input type="hidden" name="hidSyokiHyoji"     value="<%= Request("hidSyokiHyoji") %>">
<input type="hidden" name="hidSearchPhase"    value="">
<input type="hidden" name="hidDispPhase"      value="<%= Request("hidDispPhase")%>">
<input type="hidden" name="hidDispJisseki"    value="<%= agstrTitleHyojiFlg%>">
<input type="hidden" name="hidBaseDay"        value="<%= Request("hidBaseDay")%>">
<input type="hidden" name="hidNouhinDay"      value="<%= agstrNouhinDay %>">
<input type="hidden" name="hidNouhinKbn"      value="<%= Request("hidNouhinKbn")%>">
<input type="hidden" name="hidHaisoPtn"       value="<%= Request("hidHaisoPtn")%>">
<input type="hidden" name="hidTitleHyoujiFlg" value="<%= agstrTitleHyojiFlg%>">
<input type="hidden" name="frmName"           value="<%= agstrfrmName%>">
<input type="hidden" name="hidFlgGhf010"      value="<%= Request("hidFlgGhf010")%>">
<input type="hidden" name="hidTanaoroshiBi"   value="<%= agstrTanaoroshiDay%>">
<%
End Sub
%>

<%
Sub asHTMLMeisai_iPad()
'************************************************************************
'*  関数名　　: Sub asHTMLMeisai_iPad() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML文作成(iPad向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*            : Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	Dim xRow
	Dim xTextType		'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
	Dim xHachuho
	
	'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If
%>
<style type="text/css" media="all">
<!--
table.TblFntSize_10 tr td{
	font-size:10pt;
}
-->
</style>
<div id="divFoodMeisaiBody" class="foodMeisaiBody">
	<table class="tbl_radius tbl_shadow tbl_border" style="width:97%;">
	<tr class="cell_header">
		<td align="center" width="*">食材名【規格】</td>
		<td align="center" width="70px">納品日</td>
		<td align="center" width="80px">発注済量</td>
		<td align="center" width="290px">発注量</td>
	</tr>
	<%For xRow = 0 To UBound(agstrHyojiTbl,2)%>
		<%
		'表示食材名設定
		Dim xFoodName
		xFoodName = cfSetSpace(agstrHyojiTbl(G_CON_SYOKUNM, xRow))
		'　規格が有る場合表示
		If Not ((agstrHyojiTbl(G_CON_KIKAKUNM, xRow) = "") Or Isnull(agstrHyojiTbl(G_CON_KIKAKUNM, xRow))) Then
			xFoodName = xFoodName & "【" & agstrHyojiTbl(G_CON_KIKAKUNM, xRow) & "】"
		End If
		'インデックス
		Dim index
		Dim index2
		index  = Right("000" & CStr(xRow), 3)
		index2 = Right("000" & CStr(xRow+1), 3)
		'発注数量
		Dim xAmount
		xAmount = CStr(agstrHyojiTbl(G_CON_SU,xRow))
		If xAmount = "0" Then
				xAmount = ""
		End If
		%>
		<%'発注方法セット%>
		<%if isnull(agstrHyojiTbl(G_CON_HACHUHO,xRow)) then%>
			<% xHachuho = "-1" %>
		<%else%>
			<% xHachuho = agstrHyojiTbl(G_CON_HACHUHO,xRow) %>
		<%end if%>
	<tr class="cell_field2_<%=(xRow Mod 2) + 1%>" id="anchor_<%= index2%>">
		<td>
			       
			<table style="width:97%;">
			<tr style="height:26px;">
			    <td width="50px" align="center">
			        <button class="disabledSwitchBtn" onclick="afFoodDetailToggle('<%=index%>');">
			            <font id="fontDispSwitch_<%=index%>">▼</font>
			        </button>
			    </td>
			    <td align="left">
			        <font style="font-size:10pt; font-weight:bolder;">
						<%= xFoodName%>
						<%'　入り数が1以外の場合表示%>
						<%If (cfSetSpace(agstrHyojiTbl(G_CON_IRISU, xRow)) <> "1") Then%>
						<font color="blue">(入数:<%= cfSetSpace(agstrHyojiTbl(G_CON_IRISU, xRow))%>)</font>
						<%End If%>
					</font>
			    </td>
			    <td width="5px" align="center">
					<input type="text" onfocus="this.blur();" style="width:30px; position:relative; left:-1500px;"><%'← "次へ"、"前へ"で移動させないためのテキストボックス%>
			    </td>
			</tr>
			<tr>
			    <td colspan="3">
			        <div id="divFoodDetail_<%=index%>" style="display:none;">
			            <table align="center" style="width:90%; margin-bottom:5px;" class="TblFntSize_10">
			            <tr>
			                <td colspan="3"><hr size="1"></td>
			            </tr>
			            <tr>
			                <td width="60px">食材CD</td>
			                <td width="10px">：</td>
			                <td width="*"><%= cfSetSpace(agstrHyojiTbl(G_CON_SYOKUCD, xRow))%></td>
			            </tr>
			            <tr>
			                <td>仕入先名</td>
			                <td>：</td>
			                <td><%= cfSetSpace(agstrHyojiTbl(G_CON_SHIIRENM, xRow))%></td>
			            </tr>
			            <tr>
			                <td>単価</td>
			                <td>：</td>
			                <td><%= cfSetSpace(agstrHyojiTbl(G_CON_TANKA, xRow))%></td>
			            </tr>
			            <%if agstrHyojiTbl(G_CON_ZAIKO, xRow) <> "" then%>
			            <tr>
			                <td>棚卸数</td>
			                <td>：</td>
			                <td><%= cfSetSpace(agstrHyojiTbl(G_CON_ZAIKO, xRow))%></td>
			            </tr>
			            <%end if%>
						<%if cint(xHachuho) > 0then	'発注方法対象外以外の指定有%>
							<tr>
							    <td>自動計算分</td>
							    <td>：</td>
							    <td><%= cfSetSpace(agstrHyojiTbl(G_CON_AUTOSU, xRow))%></td>
							</tr>
						<%end if %>
						<%if cint(xHachuho) > 0then	'発注方法対象外以外の指定有%>
			            <tr>
			                <td>発注点</td>
			                <td>：</td>
			                <td><%= cfSetSpace(agstrHyojiTbl(G_CON_HACHUTEN, xRow))%></td>
			            </tr>
						<%end if %>
						<%if cint(xHachuho) > 0then	'発注方法対象外以外の指定有%>
							<%select case cint(xHachuho)
								case 3 '発注方法：適正(発注点)%>
								<tr>
								    <td>適正在庫</td>
								    <td>：</td>
								    <td><%= cfSetSpace(agstrHyojiTbl(G_CON_TEKISEI, xRow))%></td>
								</tr>						
							<%	case 4 '発注方法：定量(発注点)%>
								<tr>
								    <td>定量数</td>
								    <td>：</td>
								    <td><%= cfSetSpace(agstrHyojiTbl(G_CON_TEIRYO, xRow))%></td>
								</tr>
							<%end select %>
						<%end if %>
			            <%If CStr(agstrHyojiTbl(G_CON_TEKIYOKBN,xRow)) <> "0" Then%>
			            <tr>
							<td colspan="3">
								<a href="javascript:asOpenTekiyouNyuryoku('<%=agstrHyojiTbl(G_CON_SYOKUCD,xRow)%>');">摘要入力</a>
							</td>
			            </tr>
			            <%End If%>
			            </table>
			        </div>
			    </td>
			</tr>
			</table>
		</td>
		<td align="center">
			<%= cfSetSpace(right(agstrHyojiTbl(G_CON_NOUHIN,xRow),5))%>
		</td>
		<td align="right">
			<%If CStr(agstrHyojiTbl(G_CON_SUMISU, xRow)) = "0" Then%>
			&nbsp;
			<%Else%>
			<%= agstrHyojiTbl(G_CON_SUMISU, xRow)%>
			<%End If%>
		</td>
		<td>	
			<table width="100%">
			<tr>
				<td width="105px" align="center">
				    <input type="<%=xTextType%>" class="txtAmount number" maxlength="9" id="inputFoodAmount_<%=index%>" name="txtHacchuryo<%=xRow%>" value="<%= xAmount%>"
				           onchange="document.frmKoushin.hidKingaku<%=xRow%>.value=asKingakuKeisan(<%=agstrHyojiTbl(G_CON_SUMISU,xRow)%>,<%=agstrHyojiTbl(G_CON_IRISU,xRow)%>,<%=agstrHyojiTbl(G_CON_TANKA,xRow)%>,this.value);"
				           onblur="return false;myScroll.scrollToElement(document.getElementById('anchor_' + '<%=index%>'), '0'); " /><%'← onblur時の移動無効化%>
				</td>
				<td width="*" align="left">
				    <font style="font-size:14px;"><%= cfSetSpace(agstrHyojiTbl(G_CON_HACHUTANI, xRow))%></font>
				</td>
				<td width="65px">
				    <input type="button" id="inputFoodAmountAdd_<%=index%>" class="btnAmountAdd" style="background-color:lightgray;"  value="＋" />
				</td>
				<td width="65px">
				    <input type="button" id="inputFoodAmountMinus_<%=index%>" class="btnAmountMinus" style="background-color:lightgray;" value="－" />
				</td>
		    </tr>
		    </table>
		</td>
	</tr>
	<%'ワーク更新時に利用するデータ%>
	<input type="hidden" id="hidSyokuzaiCd<%=index%>" name="hidSyokuzaiCd<%=xRow%>" value="<%= cfSetSpace(agstrHyojiTbl(G_CON_SYOKUCD, xRow))%>" />
	<input type="hidden" id="hidNouhinbi<%=index%>"   name="hidNouhinbi<%=xRow%>"   value="<%= agstrHyojiTbl(G_CON_NOUHIN,xRow)%>" />
	<input type="hidden" id="hidKingaku<%=index%>"    name="hidKingaku<%=xRow%>"    value="<%= cfSetSpace(agstrHyojiTbl(G_CON_KINGAKU,xRow))%>" />
	<%Next%>
	</table>
	<%'余白%>
	<table align="center" style="height:250px;">
	<tr><td>&nbsp;</td></tr>
	</table>
</div>
<%
'******* hiddenで持っていくデータ ****************************************************************************************
'フェイズ,発注締時刻,件数,企業CD,店舗CD,部門CD,発注日,レコードナンバー,店舗起動or本部起動,発注分類CD(コマンドボタン用)
'各行の発注数量,各行の納品日,各行の仕入先CD,ID(更新用),更新チェック時間
'*************************************************************************************************************************
%>
<input type="hidden" name="hidPhase"          value="1">
<input type="hidden" name="hidKensu"          value="<%= xRow%>">
<input type="hidden" name="hidKigyoCd"        value="<%= aglngKigyoCd %>">
<input type="hidden" name="hidTenpoCd"        value="<%= aglngTenpoCd %>">
<input type="hidden" name="hidBumonCd"        value="<%= aglngBumonCd %>">
<input type="hidden" name="hidKamokuCd"       value="<%= aglngKamokuCd %>">
<input type="hidden" name="hidHacchuDay"      value="<%= agstrHacchuDay %>">
<input type="hidden" name="hidRecNum"         value="<%= aglngRecNum %>">
<input type="hidden" name="hidTenpoHonbuFlg"  value="<%= Request("hidTenpoHonbuFlg") %>">
<input type="hidden" name="selHBunrui"        value="<%= agstrHBunruiCd %>">
<input type="hidden" name="selShiiresaki"     value="<%= Request("selShiiresaki") %>">
<input type="hidden" name="hidWhereFlg"       value="<%= agstrHaisoKbn %>">
<input type="hidden" name="selDaibunrui"      value="<%= aglngDaibunruiCd %>">
<input type="hidden" name="txtSyokuzaiName"   value="<%= agstrSyokuzaiName %>">
<input type="hidden" name="hidChkTime"        value="<%= agstrChkTime %>">
<input type="hidden" name="hidWkTime"         value="<%= agstrWkTime %>">
<input type="hidden" name="hidHJyokyoWkTime"  value="<%= Request("hidHJyokyoWkTime")%>">
<input type="hidden" name="hidZensyuRiyou"    value="<%= agstrZensyuRiyou %>">
<input type="hidden" name="hidMenuHyoji"      value="<%= Request("hidMenuHyoji") %>">
<input type="hidden" name="hidZumiKensaku"    value="<%= Request("hidZumiKensaku") %>">
<input type="hidden" name="selKensu"          value="<%= Request("selKensu")%>">
<input type="hidden" name="hidJkbn"           value="<%= agintAutokbn%>">
<input type="hidden" name="hidIchiranTime"    value="<%= Request("hidIchiranTime")%>">
<input type="hidden" name="hidIchiranWkTime"  value="<%= Request("hidIchiranWkTime") %>">
<input type="hidden" name="hidSyokiHyoji"     value="<%= Request("hidSyokiHyoji") %>">
<input type="hidden" name="hidSearchPhase"    value="">
<input type="hidden" name="hidDispPhase"      value="<%= Request("hidDispPhase")%>">
<input type="hidden" name="hidDispJisseki"    value="<%= agstrTitleHyojiFlg%>">
<input type="hidden" name="hidBaseDay"        value="<%= Request("hidBaseDay")%>">
<input type="hidden" name="hidNouhinDay"      value="<%= agstrNouhinDay %>">
<input type="hidden" name="hidNouhinKbn"      value="<%= Request("hidNouhinKbn")%>">
<input type="hidden" name="hidHaisoPtn"       value="<%= Request("hidHaisoPtn")%>">
<input type="hidden" name="hidTitleHyoujiFlg" value="<%= agstrTitleHyojiFlg%>">
<input type="hidden" name="frmName"           value="<%= agstrfrmName%>">
<input type="hidden" name="hidFlgGhf010"      value="<%= Request("hidFlgGhf010")%>">
<input type="hidden" name="hidTanaoroshiBi"   value="<%= agstrTanaoroshiDay%>">
<%
End Sub
%>





<%
'*******************************************************************************
'                                  エラー画面
'*******************************************************************************
%>

<%
Function afGetErrorMessage_Common(xErrCd)
'************************************************************************
'*  関数名　　: Function afGetErrorMessage_Common() 
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ取得
'*  引数　　　: xErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xMsg
	
	'メッセージ作成	
	Select Case xErrCd
		Case "1"
			xMsg="仕入先マスタ関連に必要なデータが存在しませんでした"
		Case "2"
			xMsg="大分類マスタ関連に必要なデータが存在しませんでした"
		Case "3"
			xMsg="発注方法が指定されていません"
		Case "4"
			xMsg="店舗仕入先選択マスタに必要なデータが存在しませんでした"
		Case "5"
			xMsg="締時刻が設定されていません"
		Case "6"
			xMsg="規定発注方法の指定が誤っています"
		Case "7"
			xMsg="納品日が指定されていない仕入先が存在しました"
		Case "8"
			xMsg="仕入先が選択されていません"
		Case "9"
			xMsg="入力した発注日を過ぎました。<br>発注条件指定からやり直してください"
		Case "10"
			xMsg="締時間をまたいでの発注入力はできません"
		Case "11"
			xMsg="締時刻が設定されてない仕入先が存在しました"
		Case "12"
			xMsg="店舗マスタが選択されていません"
		Case "13"
			xMsg="締時間を過ぎていますので発注入力はできません"
		Case "14"
			xMsg="発注分類マスタに必要なデータが存在しませんでした"
		Case "967"
			xMsg="配送情報が変更されていますので処理できません"
		Case "97"
			xMsg="ワークテーブル使用時にエラーが起こりました"
		Case "98"
			xMsg="マスタデータが削除されているので<br>処理できませんでした"
		Case "99"
			xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
	
	'メッセージ返却
	afGetErrorMessage_Common = xMsg
End Function
%>

<%
Sub asHTMLError_PC(vErrCd)
'************************************************************************
'*  関数名　　: Sub asHTMLError_PC() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<%= vErrCd%>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通レイアウト
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
%>

<%
Sub asHTMLDefaultError_iPhone(vErrMsg, vPhase)
'************************************************************************
'*  関数名		: Sub asHTMLDefaultError_iPhone() 
'*  版数		: 001
'*  機能概要	: デフォルト画面のエラーメッセージ表示HTML(iPhone向け)
'*  引数		: vErrMsg : エラーメッセージ
'*				: vPhase  : 処理フェーズ
'*  備考		:
'*  更新履歴	: 2011/04/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xReturnForm
	
	'戻り先の設定
	xReturnForm = ""
	Select Case CInt(vPhase)
		Case 0
			xReturnForm = "frmBackHacchujokyo"
		Case 1
			xReturnForm = "frmBackHacchujokyo"
		Case 2
			If Request("hidFlgGhf010") = "1" Then
				'発注条件設定経由の場合、戻るボタン表示
				xReturnForm = "frmBackHacchuShitei"
			End If
	End Select
	If xReturnForm = "" Then
		xReturnForm = "frmBackMenu"
	End If
	
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderKensaku_Webkit(CInt(vPhase))
%>
</head>
<body OnLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
    <table width="100%" height="100%">
	<tr>
	    <td align="left">
	        <table>
	        <tr>
	            <td width="5px">
	            </td>
	            <td>
	                <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;" >
	                <canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
	                <font class="arrowBtn" onclick="document.<%= xReturnForm%>.submit();">戻　る</font>
	                <script>
	                <!--
	                cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
	                cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
	                -->
	                </script>
	                </div>
	            </td>
	        </tr>
	        </table>
	    </td>
	</tr>
	</table>
</header>

<!--発注状況一覧に戻る-->
<form action="../ghf100/default.asp" method="POST" name="frmBackHacchujokyo" target="_top">
	<input type="hidden" name="hidHacchuDay"     value="<%= Request("hidHacchuDay")%>">
	<input type="hidden" name="hidTenpoCd"       value="<%= Request("hidTenpoCd")%>">
	<input type="hidden" name="hidBumonCd"       value="<%= Request("hidBumonCd")%>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= Request("hidHBunruiCd")%>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg")%>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= Request("hidZensyuRiyou")%>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji")%>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji")%>">
	<input type="hidden" name="hidWkTime"        value="<%= Request("hidWkTime")%>">
	<input type="hidden" name="hidBaseDay"       value="<%= Request("hidBaseDay")%>">
	<input type="hidden" name="hidPhase"         value="3">
	<input type="hidden" name="hidKamoku"        value="<%= Request("hidKamoku")%>">
</form>
<%'発注条件設定に戻る%>
<form action="../ghf010/default.asp" method="POST" name="frmBackHacchuShitei" target="_self">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>

<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%= vErrMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>

<%
Sub asHTMLDefaultError_iPad(vErrMsg, vPhase)
'************************************************************************
'*  関数名		: Sub asHTMLDefaultError_iPad() 
'*  版数		: 001
'*  機能概要	: デフォルト画面のエラーメッセージ表示HTML(iPad向け)
'*  引数		: vErrMsg : エラーメッセージ
'*				: vPhase  : 処理フェーズ
'*  備考		:
'*  更新履歴	: 2011/04/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xReturnForm
	
	'戻り先の設定
	xReturnForm = ""
	Select Case CInt(vPhase)
		Case 0
			xReturnForm = "frmBackHacchujokyo"
		Case 1
			xReturnForm = "frmBackHacchujokyo"
		Case 2
			If Request("hidFlgGhf010") = "1" Then
				'発注条件設定経由の場合、戻るボタン表示
				xReturnForm = "frmBackHacchuShitei"
			End If
	End Select
	If xReturnForm = "" Then
		xReturnForm = "frmBackMenu"
	End If
	
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderKensaku_Webkit(CInt(vPhase))
%>
</head>
<body OnLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
    <table width="100%" height="100%">
	<tr>
	    <td align="left">
	        <table>
	        <tr>
	            <td width="5px">
	            </td>
	            <td>
	                <div id="divArrowBtnBack" style="width:80px; height:48px; position:relative; top:0px; left:0px;" >
	                <canvas id="canvasArrowBtnBack" width="80px" height="48px"></canvas>
	                <font class="arrowBtn" onclick="document.<%= xReturnForm%>.submit();">戻　る</font>
	                <script>
	                <!--
	                cfArrowBoxFill("canvasArrowBtnBack", 80, 48, 16, 4, "left");
	                cfArrowBoxStroke("canvasArrowBtnBack", 80, 48, 16, 4, "left", "dimgray");
	                -->
	                </script>
	                </div>
	            </td>
	        </tr>
	        </table>
	    </td>
	</tr>
	</table>
</header>

<!--発注状況一覧に戻る-->
<form action="../ghf100/default.asp" method="POST" name="frmBackHacchujokyo" target="_top">
	<input type="hidden" name="hidHacchuDay"     value="<%= Request("hidHacchuDay")%>">
	<input type="hidden" name="hidTenpoCd"       value="<%= Request("hidTenpoCd")%>">
	<input type="hidden" name="hidBumonCd"       value="<%= Request("hidBumonCd")%>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= Request("hidHBunruiCd")%>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg")%>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= Request("hidZensyuRiyou")%>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji")%>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji")%>">
	<input type="hidden" name="hidWkTime"        value="<%= Request("hidWkTime")%>">
	<input type="hidden" name="hidBaseDay"       value="<%= Request("hidBaseDay")%>">
	<input type="hidden" name="hidPhase"         value="3">
	<input type="hidden" name="hidKamoku"        value="<%= Request("hidKamoku")%>">
</form>
<%'発注条件設定に戻る%>
<form action="../ghf010/default.asp" method="POST" name="frmBackHacchuShitei" target="_self">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>

<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%= vErrMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>




<%
Sub asHTMLKensakuError_iPhone(vErrMsg, vPhase)
'************************************************************************
'*  関数名		: Sub asHTMLKensakuError_iPhone() 
'*  版数		: 001
'*  機能概要	: 検索画面のエラーメッセージ表示HTML(iPhone向け)
'*  引数		: vErrMsg : エラーメッセージ
'*				: vPhase  : 処理フェーズ
'*  備考		:
'*  更新履歴	: 2011/04/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xReturnForm
	Dim xTitle
	
	'終了確認メッセージ
	If CInt(vPhase) = 2 Then
		xTitle = "食材別発注入力"
	Else
		xTitle = "発注入力"
	End If
	
	'戻るボタンの表示可否
	xReturnForm = ""
	Select Case CInt(agDispPhase)
		Case 0
			xReturnForm = "frmBackHacchujokyo"
		Case 1
			xReturnForm = "frmBackHacchujokyo"
		Case 2	'食材別発注
			If Request("hidFlgGhf010") = "1" Then
				'発注条件設定経由の場合、戻るボタン表示
				xReturnForm = "frmBackHacchuShitei"
			End If
	End Select
	
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderKensaku_Webkit(CInt(vPhase))
%>
<script Language="JavaScript">
<!--
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd xTitle %>
	return true;
}
-->
</script>
</head>
<body OnLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
    <table width="100%" height="100%">
	<tr>
	    <td align="left">
	        <table>
	        <tr>
	            <td>
	                <div id="divArrowBtnTop" style="width:55px; height:36px; position:relative; top:0px; left:0px;">
	                <canvas id="canvasArrowBtnTop" width="80px" height="36px"></canvas>
	                <font class="arrowBtn" onclick="if(afAskEnd()){frmBackTop.submit();}">トップ</font>
	                <script>
	                <!--
	                cfArrowBoxFill("canvasArrowBtnTop", 70, 36, 9, 4, "left");
	                cfArrowBoxStroke("canvasArrowBtnTop", 70, 36, 9, 4, "left", "dimgray");
	                -->
	                </script>
	                </div>
	            </td>
	            <td>
	                <div id="divArrowBtnMenu" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
	                <canvas id="canvasArrowBtnMenu" width="85px" height="36px"></canvas>
	                <font class="arrowBtn" onclick="if(afAskEnd()){frmBackMenu.submit();}">メニュー</font>
	                <script>
	                <!--
	                <%If xReturnForm <> "" Then%>
	                cfArrowBoxFill("canvasArrowBtnMenu", 90, 36, 9, 4, "left");
	                cfArrowBoxStroke("canvasArrowBtnMenu", 90, 36, 9, 4, "left", "dimgray");
	                <%Else%>
	                cfArrowBoxFill("canvasArrowBtnMenu", 75, 36, 9, 4, "left");
	                cfArrowBoxStroke("canvasArrowBtnMenu", 75, 36, 9, 4, "left", "dimgray");
	                <%End If%>
	                -->
	                </script>
	                </div>
	            </td>
	            <%If xReturnForm <> "" Then%>
	            <td>
	                <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;" >
	                <canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
	                <font class="arrowBtn" onclick="if(afAskEnd()){document.<%= xReturnForm%>.submit();}">戻　る</font>
	                <script>
	                <!--
	                cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
	                cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
	                -->
	                </script>
	                </div>
	            </td>
	            <%End If%>
	        </tr>
	        </table>
	    </td>
	</tr>
	</table>
</header>
<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>
<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%= vErrMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>




<%
Sub asHTMLMeisaiError_iPad(vErrMsg)
'************************************************************************
'*  関数名　　: Sub asHTMLMeisaiError_iPad() 
'*  版数　　　: 001
'*  機能概要　: 明細画面のエラーHTML文作成(iPad向け)
'*  引数　　　: vErrMsg : エラーメッセージ
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderKensaku_Webkit(CInt(agDispPhase))
%>
<script type="text/javascript">
<!--
function afConfirmChangePage(){return true;}
-->
</script>
</head>
<body>

<header class="global-header">
    <!--#INCLUDE FILE="../arrowbtn/arrowbtn_meisai_noupdate_ipad.asp"-->
</header>

<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>

<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-100px;"><%= vErrMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>


<%
Sub asHTMLMeisaiError_iPhone(vErrMsg)
'************************************************************************
'*  関数名　　: Sub asHTMLMeisaiError_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 明細画面のエラーHTML文作成(iPhone向け)
'*  引数　　　: vErrMsg : エラーメッセージ
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderKensaku_Webkit(CInt(agDispPhase))
%>
<script type="text/javascript">
<!--
function afConfirmChangePage(){return true;}
-->
</script>
</head>
<body OnLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
	<!--#INCLUDE FILE="../arrowbtn/arrowbtn_meisai_noupdate_iphone.asp"-->
</header>

<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>

<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%= vErrMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>
