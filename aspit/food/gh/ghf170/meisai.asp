<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="meisaicommon.asp"-->
<!--#INCLUDE FILE="htmlcommon.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="UserActionLog.asp" -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2004/03/10 Ver 001 版数を001とする  by 山村
'*              : 2007/06/26 Rev7.6.26 ログ出力追加 by 安倍
'*              : Rev 12.6.14 発注ログ出力機能追加 by 鈴木
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%><html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<%
'変数宣言

Dim agstrHacchujime			'発注締時刻
Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数
Dim agstrChkTime			'更新チェック時間
Dim agDispPhase				'フェーズ(0:仕入先別,1:納品日別,2:食材別)
Dim aglngKamokuCd			'科目CD
Dim aglngSelPage

Dim agDispSize				'画面サイズ(0:1024*768以上,1:1024*768未満)

Const CON_SHIIRE = 1					'発注日指定
Const CON_NOUHIN = 0					'納品日指定
Const CON_SYOKUZAI = 2					'直近納品日

	'セッションチェック
	if cfSessionChk then 
		if cfConnectDatabase = false then	'DB接続
			call asKoushinHTML(99,"")
		else
			'メイン処理
			call asMain		
			call cfCloseDatabase	'DB接続解除
		end if
	end if
	

%>

<%	
Sub asMain()
Dim xTemp	'Temp
Dim xTemp2	'Temp

	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	if Request("chkSize")="0" then
		agDispSize=0
	else
		agDispSize=1
	end if
	
	'初期化
	agintError = 0									'エラーコード(初期化)
	
	'引継情報取得
	aglngKigyoCd = Session("wk_ComCD")				'企業CD
	aglngBumonCd = Request("selBumon")				'部門CD
	aglngTenpoCd = Request("selTenpo")				'店舗CD
	aglngUserCd = Session("LogonID")				'ユーザID
	agintHyojiKensu = Request("selKensu")			'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")				'ページのレコードナンバー
	agstrBaseDay = Request("hidBaseDay")			'発注日
	agstrWkTime = Request("hidWkTime")				'ワークファイル登録用作成日時
	agstrWkID = SESSION.SessionID					'SESSIONID
	agstrSyokzaiNm = Request("txtSyokuzaiNm")		'食材名称
	agFromCd = Request("txtFromCd")					'食材CDFROM
	agToCd = Request("txtToCd")						'食材CDTO
	agintTenpoKbn = Request("hidTenpoKbn")			'店舗区分
	aglngKamokuCd = Request("selKamoku")			'科目CD
	
	agDispPhase = Request("hidrdoDate")
	aglngSelPage = Request("hidSelPage")
	If aglngSelPage = "" Then
		aglngSelPage = 1
	End If
	
	'検索条件
	if cstr(Request("selHBunrui")) = "NOSELECT" or cstr(Request("selHBunrui"))="" then	'発注分類CD
		agstrHBunruiCd = 0
	else
		agstrHBunruiCd = Request("selHBunrui")			
	end if
	aglngShiireCd = Request("selShiiresaki")			'仕入先CDまたは配送部門CD
	if aglngShiireCd = "NOSELECT" or aglngShiireCd = ""  then
		aglngShiireCd = "0"
	end if
	if left(aglngShiireCd,1) = "h" then
	'配送部門CDが検索条件
		aglngShiireCd = right(aglngShiireCd,len(aglngShiireCd)-1)
		agstrHaisoKbn = "1"
	else
	'仕入先CDが検索条件
		agstrHaisoKbn = "0"
	end if
	aglngDaibunruiCd = Request("selDaibunrui")			'大分類CD
	if aglngDaibunruiCd = "NOSELECT" or aglngDaibunruiCd="" then
		aglngDaibunruiCd = "0"
	end if
	'表示条件
	
	agstrChkTime = Request("hidChkTime")				'更新チェック時間
	
	if agstrChkTime = "" or Isnull(agstrChkTime) then
		agstrChkTime = cfSetDatetime()					'他ﾕｰｻﾞからの更新チェック時間
	end if

	'発注日(本日度)取得
	if Not(afGetHacchuDay()) then
		agintError=99
		call asKoushinHTML(agintError,"")
		exit sub
	end if
		
	'M_店舗から地区CD
	xStr = "SELECT 地区CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
	select case cfGetSearchData(xStr,aglngChikuCd,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		Call csOutputLogtxt("asMain(meisai.asp)", Err.Description & "【SQL】" & xStr, "Error", "ghf170")
		agintError=99
		call asKoushinHTML(agintError,"")
		exit sub
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	select case Request("hidPhase")
	case "1","3"
		'ワークテーブルを更新
		if Not(afWkKoushin()) then 
			call asKoushinHTML(agintError,"")
			exit sub
		end if
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		'再検索時
		if Request("hidPhase") = "3" then 
			call asKoushinHTML(3,"")
			exit sub
		end if
		'操作ログ(更新開始)
		Call asPutUserActionLog_Update_Start()
		'データ更新
		if Not(afUpdData()) then 
''			call asKoushinHTML(agintError,"")
			exit sub
		end if
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		if cint(agErrCnt) = 0 then
		'更新終了HTML文作成
			call asKoushinHTML(2,"")
		else
		'締時刻エラーにより更新しなかった仕入先存在時
			call asTimeoutHTML(1)
		end if
		exit sub
	case "2"
	'改ページ処理
		'ワークテーブルを更新
		if afWkKoushin = false then 
			if agintError <> 0 then
				'エラー
				call asKoushinHTML(agintError,"")
				exit sub
			end if
			exit sub
		end if
	case else
	'検索初回時

		if agstrWkTime = "" then
			agstrChkTime = cfSetDatetime()	'更新チェック時間
			agstrWkTime = agstrChkTime
		end if
						
		'食材データ取得
		select case afDataGet() 
		case SQL_DATA_NONE
		case SQL_NG
			agintError = 99
			call asKoushinHTML(agintError,"")
			exit sub
		case else
'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

			agstrVirtualDay=agstrBaseDay	'発注想定日
			select case cint(Request("hidrdoDate"))
			case CON_SHIIRE
			'指定発注日の発注予定仕入先取得
				if Not(afGetDayHaiso(agstrWkID,agstrWkTime,aglngKigyoCd,aglngTenpoCd,aglngBumonCd,aglngChikuCd,aglngShiireCd,agstrHaisoKbn,agstrBaseDay)) then 
					call asKoushinHTML(agintError,"")
					exit sub
				end if
			case CON_NOUHIN
			'指定納品日チェック
				if Not(afChkDayHaiso(agstrWkID,agstrWkTime,aglngKigyoCd,aglngTenpoCd,aglngBumonCd,aglngChikuCd,aglngShiireCd,agstrHaisoKbn,agstrBaseDay,"","")) then 
					call asKoushinHTML(agintError,"")
					exit sub
				end if
			case CON_SYOKUZAI
			'直近納品日取得
				if Not(afGetNearDayHaiso(agstrWkID,agstrWkTime,aglngKigyoCd,aglngTenpoCd,aglngBumonCd,aglngChikuCd,aglngShiireCd,agstrHaisoKbn,agstrBaseDay)) then 
					call asKoushinHTML(agintError,"")
					exit sub
				end if
			end select
			
'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

			if Not(afGetHachuData()) then
				call asKoushinHTML(agintError,"")
				exit sub
			end if
				
		end select
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
	end select

	'ワークテーブルからデータ取得
	if Not(afGetDataTbl()) then
		'エラー画面へ
		call asKoushinHTML(agintError,"")
		exit sub
	else
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		if agintError <> 0 then
			call asKoushinHTML(agintError,"")
			exit sub
		end if
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆
	
	call asMakeHTML
	call cfSrchWriteEndLog(false,agResWKTime)	

End sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/22 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xButtonNext
Dim xButtonBack
Dim xIdx
Dim xHeight

	if cint(agDispSize)=1 then
		xHeight="28px"
	else
		xHeight="48px"
	end if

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
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraTitle.frmKensaku.selTenpo.value="";
	parent.fraTitle.frmKensaku.selBumon.value="";
	parent.fraTitle.frmKensaku.hidrdoDate.value="";
	parent.fraTitle.frmKensaku.hidBaseDay.value="";
	parent.fraTitle.frmKensaku.hidUpdFlg.value="0";
	parent.fraKensaku.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>";
}
//指定ページへ移動
function MovePage(xNum)
{
	ajDisable(true);
	frmKoushin.action="meisai.asp";
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidPhase.value=2;
	frmKoushin.hidRecNum.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmKoushin.submit();
}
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

<body OnLoad="idStatus.innerText='';CommandRedrawKoushinOK();document.frmKoushin.txtHacchuryo0.focus();setWkTime();parent.fraCommand.asWinClose();">
	<div id="Layer_Top" style="position:absolute; width:100%; height:25px; z-index:2;top: 0px;left:3px;">
	<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
	<table style="margin: auto;" width="800px" height="<%=xHeight%>" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gh.gif">
	<tr height="28px" valign="bottom">
		<td NOWRAP align="center" width="2%"><input type="hidden" name="hidPageHoukou" value="0"></td>
		<!--データ更新フォーム-->
<%
	'改ページボタン表示判別
	select case agstrHyojiResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='ajDisable(true);if (ChkKoushin()){frmKoushin.hidPageHoukou.value=1;frmKoushin.hidPhase.value=2;frmKoushin.hidSelPage.value++;frmKoushin.submit();}else{ajDisable(false);}'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='ajDisable(true);if (ChkKoushin()){frmKoushin.hidPageHoukou.value=2;frmKoushin.hidPhase.value=2;frmKoushin.hidSelPage.value--;frmKoushin.submit();}else{ajDisable(false);}'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='ajDisable(true);if (ChkKoushin()){frmKoushin.hidPageHoukou.value=2;frmKoushin.hidPhase.value=2;frmKoushin.hidSelPage.value--;frmKoushin.submit();}else{ajDisable(false);}'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='ajDisable(true);if (ChkKoushin()){frmKoushin.hidPageHoukou.value=1;frmKoushin.hidPhase.value=2;frmKoushin.hidSelPage.value++;frmKoushin.submit();}else{ajDisable(false);}'>"
	end select
%>
		<!-- ボタン表示(ボタン全使用可) -->
		<td width="100px" align="right"><%=xButtonBack%></td>
		<td NOWRAP align="center" width="45%">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			<tr><td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngRecCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="ajDisable(true);if(ChkKoushin()){frmKoushin.hidSelPage.value=this.value;MovePage(frmKoushin.selPage.value);}else{frmKoushin.selPage.value=frmKoushin.hidSelPage.value;ajDisable(false);}">
				<%for xIdx=1 to (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
					if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<input type="hidden" name="hidSelPage" value=<%=aglngSelPage%>>
				<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
				</font></td></tr>
			</table></td>
		<td width="100px" align="left"><%=xButtonNext%></td></tr>
<%
	if cint(agDispSize)=1 then
%>		</table></div>	<%
	end if
	call asDispCommHTML()
	
end sub
%>

