<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/javascript.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_nouhin.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2003/11/14 Ver 001 版数を001とする  by 山村
'*              : 2007/06/01 Ver 7.5.30 ログの出力追加  by 飯塚
'*              : 2011/03/25 Ver 003 iPhone/iPad対応 by 鈴木
'*              : Rev 11.10.11 複数部門入力対応(仕入先発注) by 田坂
'*              : Rev 11.11.9 ﾏﾙﾁ端末対応(ﾀﾌﾞﾚｯﾄ・ｽﾏﾎは自動発注不可) by 神田
'*              : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*              : Rev 12.1.31 インクルードファイルの変更(haisocommon.asp ⇒ haisocommon2.asp) by 鈴木
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*            　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************

'PCログオンの場合先にヘッダ出力
If cfEqDeviceType(G_CON_DEVICE_PC) Then
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<%
End If

	'DB接続
	If Not cfConnectDatabase() Then
		Call asMakeErrorHTML(99)
		Response.End()
	End If
	
	'メイン処理
	Call asMain	
	
	Call cfSrchWriteEndLog(False, agResWKTime)	
	
	'DB接続解除
	Call cfCloseDatabase
	
%>

<%	
Sub asMain()
	Dim xTemp
	Dim xTmpAry()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'グローバル変数の初期化
	Call asSetGrobalNumber_Common(G_CON_PHASE_NOUHIN)
	
	'グローバル変数の初期化
	'入力発注日が現在日以上かチェック
	If Not afChkHacchuDay_Common(agstrHacchuDay) Then 
		Call asMakeErrorHTML(agintError)
		Exit Sub
	End If	
	
	'棚卸日取得
	if agstrTanaoroshiDay = "" then
		if cstr(agintAutokbn)<>"0" then
			If Not afGetTanaoroshi_Common(aglngKigyoCd, aglngTenpoCd, aglngBumonCd) Then
				Exit Sub
			End If
		end if	
	end if
	
	'グローバル変数の初期化
	
	'☆☆☆　Satus表示
	Call csSetPGSTATUS_Bar(1)
	
	Select Case Request("hidPhase")
		Case "3"	'▼▼▼ 仕入先移動 or 再検索時
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
		
			'再検索実行
			Call asHTMLReSearch_PC()
			Exit Sub
			
		Case "1"	'▼▼▼ 更新時処理
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
			'操作ログ出力(更新開始)
			Call asPutUserActionLog_Update_Start()
			
			If afIsZenBumon() Then
				'データ更新(haisocommon.aspのafUpdData_ZenBumon)
				If Not afUpdData_ZenBumon() Then
					If agintError <> 0 Then
						Call csOutputLogTxt(err.number, "afUpdData_ZenBumon(meisai_shiire.asp):" & err.Description, "Error", "ghf020")
						Call asMakeErrorHTML(agintError)
					End If
					Exit Sub
				End If
			Else
				'データ更新(haisocommon.aspのafUpdData)
				If Not afUpdData() Then
					If agintError <> 0 Then
						Call csOutputLogTxt(err.number, "afUpdData(meisai_shiire.asp):" & err.Description, "Error", "ghf020")
						Call asMakeErrorHTML(agintError)
					End If
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			call csSetPGSTATUS_Bar(1)
			
			If CInt(agErrCnt) = 0 Then
				'更新終了HTML文作成
				Call asKoushinHTML(2,"")
			Else
				'締時刻エラーにより更新しなかった仕入先存在時
				Call asTimeoutHTML(1)
			End If
			Exit Sub
			
		Case "2"	'▼▼▼ 改ページ時処理
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
		Case "8"	'▼▼▼ 自動計算反映処理
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
				
				'自動計算反映
				If Not afJidouKeisanHanei(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
		Case Else	'▼▼▼ 初回検索時
			If agstrWkTime = "" Then
				agstrChkTime = cfSetDatetime()	'更新チェック時間
				agstrWkTime = agstrChkTime
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
			'自動発注区分、地区CDの取得
			xStr = ""
			xStr = xStr & "SELECT 自動発注区分"
			xStr = xStr & "     , 地区CD"
			xStr = xStr & "  FROM M_店舗"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & "   AND 店舗CD = " & aglngTenpoCd 
			Select Case cfMkArraySearchData(xStr, xTemp, xTmpAry, False)		
				Case SQL_DATA_NONE
					Call asMakeErrorHTML(98)
					Exit Sub
				Case SQL_NG
					Call csOutputLogTxt(err.number, "asMain(meisai_nouhin.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf020")
					Call asMakeErrorHTML(99)
					Exit Sub
				Case SQL_SUCCESS
					'If cfEqDeviceType(G_CON_DEVICE_PC) Then
						'PCの場合
						agintAutokbn = xTmpAry(0,0)
					'Else
					'	'ﾀﾌﾞﾚｯﾄ・ｽﾏﾎの場合、『自動発注無し』で固定
					'	agintAutokbn = 0
					'End If
					aglngChikuCd=xTmpAry(1,0)
			End Select

			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)

			'食材データ取得
			Select Case afDataGet() 
				Case SQL_DATA_NONE
				Case SQL_NG
					Call csOutputLogTxt(err.number, "asMain(meisai_nouhin.asp):" & err.Description & "afDataGet()にてエラー ", "Error","ghf020")
					Call asKoushinHTML(97, "")
					Exit Sub
				Case Else
					'☆☆☆　Satus表示
					Call csSetPGSTATUS_Bar(1)

					If afIsZenBumon() Then
						'指定納品日の配送ﾁｪｯｸ(haisocommonの関数呼出)
						If Not(afChkDayHaiso_ZenBumon(agstrWkID,agstrWkTime,aglngKigyoCd,aglngTenpoCd,aglngBumonCd,aglngChikuCd,agstrShiireCd,agstrHaisoKbn,agstrNouhinDay,apstrNouhinKbn,apstrHaisoCd)) Then 
							Call csOutputLogTxt(err.number, "asMain(meisai_nouhin.asp):" & err.Description & "afChkDayHaiso_ZenBumon()にてエラー ", "Error","ghf020")
							Call asMakeErrorHTML(agintError)
							Exit Sub
						End If
					Else
						'指定納品日の配送ﾁｪｯｸ(haisocommonの関数呼出)
						If Not(afChkDayHaiso(agstrWkID,agstrWkTime,aglngKigyoCd,aglngTenpoCd,aglngBumonCd,aglngChikuCd,agstrShiireCd,agstrHaisoKbn,agstrNouhinDay,apstrNouhinKbn,apstrHaisoCd)) Then 
							Call csOutputLogTxt(err.number, "asMain(meisai_nouhin.asp):" & err.Description & "afChkDayHaiso()にてエラー ", "Error","ghf020")
							Call asMakeErrorHTML(agintError)
							Exit Sub
						End If
					End If
			
					'☆☆☆　Satus表示
					Call csSetPGSTATUS_Bar(1)
			
					If afIsZenBumon() Then
						'発注,実績データ取得(全部門用)
						If Not afGetHachuData_ZenBumon() Then 
							Call asMakeErrorHTML(agintError)
							Exit Sub
						End If
					Else
						'発注,実績データ取得
						If Not afGetHachuData() Then 
							Call asMakeErrorHTML(agintError)
							Exit Sub
						End If
					End If
			End Select
		
	End Select
	
	'☆☆☆　Satus表示
	Call csSetPGSTATUS_Bar(1)
	
	If afIsZenBumon() Then
		'ワークテーブルからデータ取得(全部門用)
		If Not afGetDataTbl_ZenBumon() Then
			Call asMakeErrorHTML(agintError)
			Exit Sub
		End If
	Else
		'ワークテーブルからデータ取得
		If Not afGetDataTbl() Then
			Call asMakeErrorHTML(agintError)
			Exit Sub
		End If
	End If
	
	If agintError <> 0 Then
		Call asKoushinHTML(agintError, "")
		Exit Sub
	End If
	
	'☆☆☆　Satus表示
	Call csSetPGSTATUS_F
	Call csClsPGSTATUS
	
	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asMakeHTML_iPad()
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asMakeHTML_iPhone()
		Exit Sub
	End If
	'PC
	Call asMakeHTML_PC()

End Sub
%>


<%
Sub asMakeHTML_PC()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_PC() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/22 Ver 001 版数を001とする  by 志藤
'*			  : Rev 11.10.11 複数部門入力対応(仕入先発注) by 田坂
'*			  : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*          　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	End Select
	
%>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
var xHtml='';
	parent.fraTitle.idDay.innerText="<%=left(agstrToday,4) & "年" & mid(agstrToday,6,2) & "月" & right(agstrToday,2) & "日 (" & WeekDayName(WeekDay(agstrToday),true) & ")"%>";
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>&hidAutokbn=<%=agintAutokbn%>";
	xHtml = "<TABLE WIDTH=150px ALIGN=center BORDER=1 CELLSPACING=0 CELLPADDING=1 bordercolor=<% = ORDER_TABLE_BORDERCOLOR %> "
	xHtml = xHtml + "bordercolordark=<% = ORDER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>"
	xHtml = xHtml + "<tr><td bgcolor=<% = ORDER_TABLE_TITLE %> height=30px align=center><strong><font color=#ff9933>"
	<%if agstrTitleHyojiFlg = true then
		if cstr(agstrZensyuRiyou) = "1" then%>
			xHtml = xHtml + "前週実績分表示</font></strong></tr></td></table>"
		<%else%>
			xHtml = xHtml + "自動計算分表示</font></strong></tr></td></table>"
		<%end if
	else%>
		xHtml = ""
	<%end if%>
	parent.fraTitle.HacchuHyoji.innerHTML = xHtml;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>&hidAutokbn=<%=agintAutokbn%>&hidJidouHattyuNoPhase=1";
}
//データ修正済みフラグON
function KakuninOn()
{
	parent.fraTitle.KakuninFlg = true;
}
//指定ページへ移動
function MovePage(xNum)
{
	ajDisable(true);
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidPhase.value=2;
	frmKoushin.hidRecNum.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmKoushin.action=frmKoushin.frmName.value;
	frmKoushin.submit();
}
//次(前)ページへ移動
function NextPage(xNum)
{
	ajDisable(true);
	if (ChkKoushin()){
		frmKoushin.hidPageHoukou.value=xNum;
		frmKoushin.action=frmKoushin.frmName.value;
		frmKoushin.hidPhase.value=2;frmKoushin.submit();
		if (xNum == 1){
			frmKoushin.hidSelPage.value++;
		}else{
			frmKoushin.hidSelPage.value--;
		}
	}else{
	ajDisable(false);}
}
//ボタンdisabled処理
function ajDisable(bMode)
{
<%	Select Case agstrHyojiResult %>
<%		Case BUTTON_NEXT %>
			document.frmKoushin.btnNext.disabled = bMode;
<%		Case BUTTON_BACK %>
			document.frmKoushin.btnBack.disabled = bMode;
<%		Case BUTTON_BOTH %>
			document.frmKoushin.btnNext.disabled = bMode;
			document.frmKoushin.btnBack.disabled = bMode;
<%	End Select %>

	document.frmKoushin.selPage.disabled = bMode;
	parent.fraCommand.imgKensaku.disabled = bMode;
	parent.fraCommand.imgHacchuzumiKensaku.disabled = bMode;
	parent.fraCommand.imgKoushin.disabled = bMode;
	if(bMode == true) {
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	} else {
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
		parent.fraCommand.imgHacchuzumiKensaku.src="../images/hacchuzumi.gif";
		parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	}
}
//-->
</script>
</head>

<%If afIsZenBumon() Then%>
<body OnLoad="CommandRedrawKoushinOK();SetHacchuryo_Sum();setWkTime();idStatus.innerText=''">
<%Else%>
<body OnLoad="CommandRedrawKoushinOK();document.frmKoushin.txtHacchuryo0.focus();setWkTime();idStatus.innerText=''">
<%End If%>
<form action="javascript:void(0);" method="post" name="frmKoushin" target="fraMeisai">
	<div id="Layer_Top" style="position:absolute; width:100%; height:25px; z-index:2;top: 0px;left:0px;">
		<table WIDTH="99%" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gh.gif">
		<tr height="28px" valign="bottom">
			<td NOWRAP align="center"></td>
			<input type="hidden" name="hidPageHoukou" value="0">
			<!-- ボタン表示(ボタン全使用可) -->
			<td width="100px" align="right">
				<%=xButtonBack%>
			</td>
			<td NOWRAP align="center" width="300px">
				<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px">
				<tr>
					<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
						<font color="white">件数：</font>
						<font color="white"><strong><% = aglngRecCnt %></strong></font>
						<font color="white">件（</font>
						<select name="selPage" style="width:45px;" onchange="ajDisable(true);if(ChkKoushin()){frmKoushin.hidSelPage.value=this.value;MovePage(frmKoushin.selPage.value);}else{frmKoushin.selPage.value=frmKoushin.hidSelPage.value;ajDisable(false);}">
							<%For xIdx = 1 To (CLng(aglngRecCnt)+CLng(agintHyojiKensu)-1)\CLng(agintHyojiKensu)%>
							<option value="<%=xIdx%>" <%If xIdx = CLng(aglngRecNum)/CLng(agintHyojiKensu)+1 Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>
						<input type="hidden" name="hidSelPage" value=<%=aglngSelPage%>>
						<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
						</font>
					</td>
				</tr>
				</table>
			</td>
			<td align="left">
				<%=xButtonNext%>
			</td>			
			<td width="5px">
				&nbsp;
			</td>
			<%if cstr(agintAutokbn)<>"0" then%>
			<td align="right" nowrap>
				<b>
					<font color="red">
						棚卸日：
							<%if agstrTanaoroshiDay<>"" then%>
								<%=agstrTanaoroshiDay%>
							<%else%>
								なし
							<%end if%>
					</font>
				</b>
			</td>
			<%end if%>
		</tr>
		</table>
	</div>	
	<%
	'共通の明細HTML出力
	Call asHTMLMeisai_PC()
	%>
	
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asMakeHTML_iPhone()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成(iPhone向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
	End Select
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit(CInt(agDispPhase))
' スクリプト読込み
Call asJavascriptMeisai_Webkit
' スクリプト読込み - 丸め処理
Call csRoundNumber
%>
</head>

<body>

	<%'ヘッダ部%>
	<div id="header">
		<!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_iphone.asp"-->
	</div>
	<%
	'戻るフォームの作成
	Call asHTMLReturnForm_Webkit()
	%>

	<%'明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
				<input type="hidden" name="hidPageHoukou" value="0">
				<input type="hidden" name="hidSelPage"    value=<%= aglngSelPage%>>
				<input type="hidden" name="chkBtnDisp"    value=<%= Request("chkBtnDisp")%>>
				<%Call asHTMLMeisai_iPhone()%>
			</form>
	    </div>
	</div>

	<%'フッタ部%>
	<div id="footer">
	    <table height="100%" width="100%">
	    <tr>
	        <td width="5px">
	        </td>
	        <td width="100px" align="left">
	            <%=xButtonBack%>
	        </td>
	        <td width="*" align="center">
	            <font size="4pt" color="white"><%=aglngSelPage%> / <%= (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)%></font>
	        </td>
	        <td width="100px" align="right">
	            <%=xButtonNext%>
	        </td>
	        <td width="5px">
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
Sub asMakeHTML_iPad()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_iPad() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成(iPad向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
	End Select
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit(CInt(agDispPhase))
' スクリプト読込み
Call asJavascriptMeisai_Webkit
' スクリプト読込み - 丸め処理
Call csRoundNumber
%>
</head>
<body>

	<%'ヘッダ部%>
	<div id="header">
	    <!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_ipad.asp"-->
	</div>
	<%
	'戻るフォームの作成
	Call asHTMLReturnForm_Webkit()
	%>

	<%'明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
				<input type="hidden" name="hidPageHoukou" value="0">
				<input type="hidden" name="hidSelPage"    value=<%= aglngSelPage%>>
				<input type="hidden" name="chkBtnDisp"    value=<%= Request("chkBtnDisp")%>>
				<%Call asHTMLMeisai_iPad()%>
			</form>
	    </div>
	</div>
		
	<%'フッタ部%>
	<div id="footer">
	    <table height="100%" width="100%">
	    <tr>
	        <td width="15px">
	        </td>
	        <td width="150px" align="left">
	            <%=xButtonBack%>
	        </td>
	        <td width="*" align="center">
	            <font size="4pt" color="white"><%=aglngSelPage%> / <%= (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)%></font>
	        </td>
	        <td width="150px" align="right">
	            <%=xButtonNext%>
	        </td>
	        <td width="15px">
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
Sub asMakeErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xMsg
	xMsg = afGetErrorMessage_Common(vErrCd)
	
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
	Call asHTMLError_PC(vErrCd)

	'☆☆☆ Satus非表示
	Call csClsPGSTATUS
	
End Sub
%>


