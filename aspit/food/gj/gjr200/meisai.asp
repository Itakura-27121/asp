<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面（再発行押下時）
'*  備考        :
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする      by 土井
'*              : 2009/10/23 Ver 002 出力順、出力対象選択を追加 by 鈴木
'*              : 2010/03/01 Rev 10.3.1 SVF化、[gjr250]追加対応 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 gjr250に業者情報の出力選択を追加 by 鈴木
'*              : 2011/09/15 Rev 11.9.15 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*              : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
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

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
//出力用aspをオープンする
function asOpenRpt(){	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","width=1200,height=950,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	afPreview();
}
function afPreview()
{
		document.frmMeisai.action="crw.asp?hidPhase=1&selHaisoG=" + frmSyuturyoku.selHaisoG.value + "&selEigyo=" + frmSyuturyoku.selEigyo.value ; 

		document.frmMeisai.target = "RptFrame";
		frmMeisai.submit();
}

//コマンドボタン制御
function CommandRedrawOK(){
	parent.fraCommand.imgHakko.disabled=false;
	parent.fraCommand.imgHakko.src="images/hakko.gif";
	parent.fraCommand.imgAllSaihakko.disabled=false;
	parent.fraCommand.imgAllSaihakko.src="images/allsaihakko.gif";
	parent.fraCommand.imgSaihakko.disabled=false;
	parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
}

//出力明細数取得
function afSetCnt(){
	var apintCnt
	apintCnt = 0

	if (frmMeisai.chkSentaku.length == null) {
		if (frmMeisai.chkSentaku.checked == true) {
			apintCnt=1;
		}
	}else{
		for (var i = 0;i<frmMeisai.chkSentaku.length;i++){
			if (frmMeisai.chkSentaku[i].checked == true){
				apintCnt = apintCnt + 1
			}
		}
	}
	if (apintCnt==0){
		alert("出力明細を選択してください")
		return false;
	}else{
		parent.fraCommand.document.imgHakko.disabled=true;
		parent.fraCommand.document.imgHakko.src="images/hakko_disable.gif";
		parent.fraCommand.document.imgAllSaihakko.disabled=true;
		parent.fraCommand.document.imgAllSaihakko.src="images/allsaihakko_disable.gif";
		parent.fraCommand.document.imgSaihakko.disabled=true;
		parent.fraCommand.document.imgSaihakko.src="images/saihakko_disable.gif";
		frmMeisai.btnUp[2].disabled=true;
		return true;
	}
}		

//プレビューボタン押下時
function afPreviewClick()
{
	document.frmSyuturyoku.hidPhase.value="2";
	document.frmSyuturyoku.submit();
}

//-->
</script>
</head>

<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agstrDateTime		'作成日時
Dim agstrPrcID          'プログラムID
		
Dim aglngKigyoCd		'ログイン企業
Dim agstrCommand		'VBへの引数
Dim agintPhase	        '出力ﾌﾗｸﾞ(0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ﾃﾞ-ﾀﾍﾞｰｽｴﾗｰ処理)
Dim agvalTblData()		'明細表示用ﾃﾞｰﾀ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ

Dim apstrLblUriagebiDate	'売上日ラベル


	'クッキー値取得
	call csGetCookie

	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/10/23 Ver 002 出力順、出力対象選択を追加 by 鈴木
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	agstrPrcID = Session("PROCID")
	agstrUserID	= Session("LogonID")			'ﾕｰｻﾞｰID
	agintPhase = cint(request("hidPhase"))		'0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ﾃﾞｰﾀ出力(ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄor選択画面),999:ｴﾗｰ処理
	
	if agintPhase=0 then
		agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
		agstrDateTime  = cfSetDatetime			'現在日時
	else
		agstrSessionID=request("hidSessionID")
		agstrDateTime=request("hidDateTime")
	end if
	
	select case agintPhase
	case 0		'更新処理(EXE起動→WK作成)
		'データベース接続
		if not cfConnectDatabase then
			exit sub
		end if

		if Request("hidCommand")<>"3" then	
			' 操作監視履歴に開始を記録
			if PG_KANSHI = "ON" then
				call cfSrchWriteLog(false, agstrDateTime)
				call cfCloseDatabase  '接続解除	
			end If
		end if

		'ワークテーブル作成
		call asMkWorkTbl
		
	case 1		'データ表示
		if Request("hidCommand")<>3 then	'ﾚﾎﾟｰﾄ表示
			call asEditHTML2			
%>
		<script language="JavaScript">
		<!--
			//asOpenRpt();
		 -->
		</script>
<%
		else								'明細表示
			'データベース接続
			if not cfConnectDatabase then
				exit sub
			end if
			call asGetData
		end if
			
	case 999	'エラー処理
		'データベース接続
		if not cfConnectDatabase then
			exit sub
		end if	
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, agstrDateTime)
		end if
			
		asDisplayMsg(request("hidErrCd"))
			
	end select
	
%>	
<body>
<form action="meisai.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidCommand" value="<%=Request("hidCommand")%>">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="hidFormat" value="<%=request("hidFormat")%>">
	<input type="hidden" name="hidErrCd">
	<input type="hidden" name="hidPage" value="<%=request("hidPage")%>">
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">
	<input type="hidden" name="hidTime" value="<%=request("hidTime")%>">
	<input type="hidden" name="chkKamoku" value="<%=request("chkKamoku")%>">
	<input type="hidden" name="chkSokei" value="<%=request("chkSokei")%>">
	<input type="hidden" name="selHaisoG" value="<%=request("selHaisoG")%>">
	<input type="hidden" name="selEigyo" value="<%=request("selEigyo")%>">
	<input type="hidden" name="chkOutput" value="<%=request("chkOutput")%>">
	<input type="hidden" name="chkOutputHikae" value="<%=request("chkOutputHikae")%>">
	<input type="hidden" name="selOrder" value="<%=request("selOrder")%>">
	<input type="hidden" name="chkHikaeInfo" value="<%=request("chkHikaeInfo")%>">
</form>
</body>
<%
end sub

sub asMkWorkTbl
'************************************************************************
'*  関数名　　: sub asMkWorkTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: VB(gjp200.exe)にて処理実行
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/10/23 Ver 002 出力順、出力対象選択を追加 by 鈴木
'*			  : 2010/03/01 Rev 10.3.1 SVF化、[gjr250]追加対応 by M.Iiduka
'************************************************************************

Dim xIdx
Dim xEXE
	
	'gjp200.exe に渡すパラメータ作成
	agstrCommand = cstr(aglngKigyoCd)								'自企業
	agstrCommand = agstrCommand & ", " & agstrSessionID				'ｾｯｼｮﾝID
	agstrCommand = agstrCommand & ", " & agstrDateTime				'作成日時
	agstrCommand = agstrCommand & ", " & Request("TaishoFrom_Year") & "/" & right("0" & Request("TaishoFrom_Month"),2)& "/" & right("0" & Request("TaishoFrom_Day"),2)	'対象期間From
	agstrCommand = agstrCommand & ", " & Request("TaishoTo_Year") & "/" & right("0" & Request("TaishoTo_Month"),2)& "/" & right("0" & Request("TaishoTo_Day"),2)		'対象期間To
	agstrCommand = agstrCommand & ", " & Request("selEigyo")		'営業CD
	agstrCommand = agstrCommand & ", " & Request("selHaisoG")		'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
	agstrCommand = agstrCommand & ", " & Request("selHaisoR")		'配送ﾙｰﾄCD
	agstrCommand = agstrCommand & ", " & Request("selKigyo")		'企業CD
	agstrCommand = agstrCommand & ", " & Request("selTenpo")		'店舗CD
	agstrCommand = agstrCommand & ", " & Request("selKbn")			'出力区分
	agstrCommand = agstrCommand & ", " & Request("chkCompName")		'会社名表示ﾌﾗｸﾞ
	agstrCommand = agstrCommand & ", " & Request("outputCompName")	'出力会社名
	agstrCommand = agstrCommand & ", " & Request("chkKamoku")		'科目計表示ﾌﾗｸﾞ
	agstrCommand = agstrCommand & ", " & Request("chkSokei")		'総計表示ﾌﾗｸﾞ
	agstrCommand = agstrCommand & ", " & agstrUserID				'ﾛｸﾞｲﾝﾕｰｻﾞID
	agstrCommand = agstrCommand & ", " & Request("hidCommand")		'押下ﾎﾞﾀﾝ
'*********************************** add-start Ver002 By 鈴木 出力順、出力対象選択を追加
	If Request("chkOutput") = "on" Then
		agstrCommand = agstrCommand & ", 1"
	Else
		agstrCommand = agstrCommand & ", 0"
	End If
	If Request("chkOutputHikae") = "on" Then
		agstrCommand = agstrCommand & ", 1"
	Else
		agstrCommand = agstrCommand & ", 0"
	End If
	agstrCommand = agstrCommand & ", " & Request("selOrder")
'*********************************** add-end   Ver002 By 鈴木
	agstrCommand = agstrCommand & ", " & ASPIT_TYPE
	If Request("chkOutputFC") = "on" Then
		agstrCommand = agstrCommand & ", 1"		'FCｵｰﾅｰ企業名優先
	Else
		agstrCommand = agstrCommand & ", 0"		'FCｵｰﾅｰ企業名優先
	End If

	'gjp200.exe 起動
	xEXE="gjp200.exe " & agstrCommand
%>
<script language="JavaScript">
<!--
	csOpenStatusWin('<%=agstrSessionID%>','<%=agstrDateTime%>',5,'<%=xEXE%>','<%=REFER_STYLESHEET%>');
 -->
</script>
<%
end sub
%>
<%
'************************************************************************
'*  関数名　　: csExecute(xFlg)
'*  機能概要　: バッチ終了後の処理
'*  引数　　　: xFlg 999:異常終了
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
%>
<script language="JavaScript">
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:
			document.frmSyuturyoku.hidPhase.value="1";
			//document.frmSyuturyoku.hidCommand.value="3";
			break;
		case 998:	//データなし
			document.frmSyuturyoku.hidPhase.value="999";
			document.frmSyuturyoku.hidErrCd.value="1";
			break;
		case 999:	//データベースエラー
			document.frmSyuturyoku.hidPhase.value="999";
			document.frmSyuturyoku.hidErrCd.value="99";
	}
		document.frmSyuturyoku.submit();
}
</script>

<%
sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細表示用データ抽出
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする	  by 土井
'*			  : 2010/03/01 Rev 10.3.1 SVF化、[gjr250]追加対応 by M.Iiduka
'*　　　　　  : 2011/09/15 Rev 11.9.15 仕入先ログイン時の金額非表示対応 by y.ikematsu
'************************************************************************
Dim xSQL

	xSQL = "SELECT 企業CD,企業名,伝票番号,店舗CD,店舗名,部門CD,部門名称,合計金額,売上日,伝票区分,納品日 "
	xSQL = xSQL & ",FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
    xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
	xSQL = xSQL & "FROM SVJ_納品明細書 "
	xSQL = xSQL & "WHERE SESSIONID='" & agstrSessionID & "'AND 作成日時='" & agstrDateTime & "' AND 表示ﾌﾗｸﾞ=0 AND 控ﾌﾗｸﾞ=0 "
	xSQL = xSQL & "ORDER BY 企業CD,FCｵｰﾅｰ企業CD,店舗CD,部門CD,納品日,売上日,伝票番号"
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xSQL,agintRcdCnt,agvalTblData,false)
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asDisplayMsg(1)
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asDisplayMsg(10)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrPrcID)
		call asDisplayMsg(999)
	'HTML文作成
	case else
		call asEditHTML
	end select
	
end sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名　　: Sub asEditHTML2() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする	  by 土井
'*  　　　　　: 2009/10/23 Ver 002 出力順、出力対象選択を追加 by 鈴木
'************************************************************************
Dim apintI
Dim apintCnt

'HTML作成
%>
<body onload="CommandRedrawOK();asOpenRpt();" onUnload="asWindowChk();">
	<form action="crw.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
		<input type="hidden" name="hidHakkoKbn" value="0">
		<input type="hidden" name="hidPhase">							
		<input type="hidden" name="chkKamoku" value="<%=Request("chkKamoku")%>">
		<input type="hidden" name="chkSokei" value="<%=Request("chkSokei")%>">
		<input type="hidden" name="chkOutput" value="<%=request("chkOutput")%>">
		<input type="hidden" name="chkOutputHikae" value="<%=request("chkOutputHikae")%>">
		<input type="hidden" name="selOrder" value="<%=request("selOrder")%>">
		<input type="hidden" name="chkOutputFC" value="<%=request("chkOutputFC")%>">
		<input type="hidden" name="chkHikaeInfo" value="<%=request("chkHikaeInfo")%>">
	</form>
	</center>
</body>
</html>
<%
end sub
%>

<%

Function afGetLblUriagebiDate()
'************************************************************************
'*  関数名      : Function afGetLblUriagebiDate()
'*  機能概要    : 売上日ラベル取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblUriagebiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='売上日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblUriagebiDate(meisai.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr250")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblUriagebiDate = "売上日"
		Case SQL_SUCCESS
			apstrLblUriagebiDate = xTemp
	End Select
	
	'正常終了
	afGetLblUriagebiDate = True
	
End Function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする	  by 土井
'*  　　　　　: 2009/10/23 Ver 002 出力順、出力対象選択を追加 by 鈴木

'************************************************************************
Dim apintI
Dim apintCnt
Dim xPx
	
	'売上日ラベル取得
	If Not afGetLblUriagebiDate() Then
		apstrLblUriagebiDate = "売上日"
	End If

'HTML作成
%>
<body onload="CommandRedrawOK();" onUnload="asWindowChk();">

	<center>
	<form action="crw.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="2" CELLPADDING="2" width="200">
	<tr height="25px"><td>
		<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);"></td><td>
		<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);"></td><td>
		<input type="button" value="プレビュー" name="btnUp" style="WIDTH: 75px" width="75" onclick="if(afSetCnt()){asOpenRpt();}"></td>
		
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
		<input type="hidden" name="hidHakkoKbn" value="1">
		<input type="hidden" name="hidPhase">							
		<input type="hidden" name="chkKamoku" value="<%=Request("chkKamoku")%>">
		<input type="hidden" name="chkSokei" value="<%=Request("chkSokei")%>">
		<input type="hidden" name="chkOutput" value="<%=request("chkOutput")%>">
		<input type="hidden" name="chkOutputHikae" value="<%=request("chkOutputHikae")%>">
		<input type="hidden" name="selOrder" value="<%=request("selOrder")%>">
		<input type="hidden" name="chkHikaeInfo" value="<%=request("chkHikaeInfo")%>">				
	</tr>
	</table>
	<%
	if agvalTblData(11,apintI) = "1" then
		xPx = "930px"
	else
		xPx = "755px"
	end if
	%>
	<!--見出し・明細部-->
	<table WIDTH="<%=xPx%>" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = REFER_TABLE_TITLE %>">
		<td width="35px" height="14px" align="center">
			<font color="white">出力</font></td>
		<td width="60px" height="14px" align="center">
			<font color="white">伝票№</font></td>
		<td width="35px" height="14px" align="center">
			<font color="white">区分</font></td>
		<td height="14px" align="center" nowrap>
			<font color="white"><% = apstrLblUriagebiDate %></font></td>
		<td width="175px" height="14px" align="center">
			<font color="white">企業名</font></td>
<%
		if agvalTblData(11,apintI) = "1" then
%>
			<td width="175px" height="14px" align="center">
				<font color="white">FCｵｰﾅｰ企業名</font></td>
<%
		end if
%>	
		<td width="175px" height="14px" align="center">
			<font color="white">店舗名</font></td>
		<td width="165px" height="14px" align="center">
			<font color="white">部門名</font></td>
		<td width="70px" height="14px" align="center">
			<font color="white">出荷金額</font></td></tr>
		
<%
	apintI = 0
	Do until apintI > ubound(agvalTblData,2)
		select case cstr(agvalTblData(9,apintI))
		case "1"
			agvalTblData(9,apintI)="返品"
		case else
			agvalTblData(9,apintI)="　"
		end select
%>
	<tr height="10px" bgcolor="<% = REFER_TABLE_FIELD %>">
		<!--出力-->
		<td width="35px" align="center">
			<input name="chkSentaku" type="checkbox" 
			value="<% = right("00000000" & agvalTblData(0,apintI),8) & right("00000000" & agvalTblData(2,apintI),8) %>"></td>
		<!--伝票№-->
		<td width="60px" align="right"><%= agvalTblData(2,apintI) %></td>
		<!--伝票区分-->
		<td width="35px" align="center"><%= agvalTblData(9,apintI) %>
		<!--売上日-->
		<td align="center" nowrap><%=mid(agvalTblData(8,apintI),5,2)%>/<%=mid(agvalTblData(8,apintI),7,2)%></td>
		<!--企業名-->
		<td width="175px"><%= cfSetSpace(agvalTblData(1,apintI)) %></td>
<%
		if agvalTblData(11,apintI) = "1" then
%>
			<!--FC企業名-->
			<td width="175px"><%= cfSetSpace(agvalTblData(13,apintI)) %></td>
<%
		end if
%>	
		<!--店舗名-->
		<td width="175px"><%= cfSetSpace(agvalTblData(4,apintI)) %></td>
		<!--部門名-->
		<td width="165px"><%= cfSetSpace(agvalTblData(6,apintI)) %></td>
		<!--出荷金額-->
<% ' --- upd sta Rev 11.9.15 ---
		If CStr(agvalTblData(14,apintI)) = "1" Then %>
			<td width="70px" align="right">&nbsp;</td>
<%		Else %>
			<td width="70px" align="right"><%= formatnumber(agvalTblData(7,apintI),0) %></td>
<%		End If
' --- upd end Rev 11.9.15 --- %>
	</tr>
		<input type="hidden" name="hidKigyoCD" value=<%=cfSetSpace(agvalTblData(0,apintI))%>>
		<input type="hidden" name="hidTenpoCD" value=<%=cfSetSpace(agvalTblData(3,apintI))%>>
		<input type="hidden" name="hidBumonCD" value=<%=cfSetSpace(agvalTblData(5,apintI))%>>
		<input type="hidden" name="hidDenpyoNo" value=<%=cfSetSpace(agvalTblData(2,apintI))%>>
		<input type="hidden" name="hidUriDate" value=<%=cfSetSpace(agvalTblData(8,apintI))%>>
		<input type="hidden" name="hidNohinDate" value=<%=cfSetSpace(agvalTblData(10,apintI))%>>		
<%
		apintI = apintI + 1
	Loop
%>
	</table>
	</form>
	</center>
</body>
</html>

<%
	call csChkChgVal("frmMeisai.chkSentaku")
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
		case 1
			apstrMsg = "検索データはありませんでした"
		case 10
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<script language="javascript">
<!--
	CommandRedrawOK();
-->
</script>

<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET  %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
<%
end sub
%>			</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>
