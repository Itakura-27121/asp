<%@ Language=VBScript %><% Option Explicit %>


<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="meisaicommon.asp" -->
<%
'************************************************************************
'*	ファイル名	: meisai.asp
'*  版数			: 001
'*  機能概要		: 検索結果表示(再発行時)
'*  備考			:
'*  更新履歴		: 2002/08/27 Ver 001 版数を001とする  by 山村
'*                  : 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
'*                  : Rev 15.7.8 本番との差異を反映 by 高木
'*                  : Rev 18.11.12 【保守対応】返品_納品明細書　タイムアウトエラー対応(help-3391) by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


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
	Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	document.frmMeisai.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	document.frmMeisai.target = "RptFrame";
	frmMeisai.submit();
}

function afPreview()
{
	document.frmMeisai.hidPhase.value = 3;
	document.frmMeisai.action='meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	document.frmMeisai.target = "fraMeisai";
	frmMeisai.submit();
}

function ajPrevOn(){
	parent.fraCommand.imgHakko.disabled=false;
	parent.fraCommand.imgHakko.src="images/Hakko.gif";
	parent.fraCommand.imgSaihakko.disabled=false;
	parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
}

//-->
</script>
<%
	call csGetCookie
%>

</head>

<%

Dim apstrSearchData()		'検索結果データ
Dim apintRecNum			'レコードナンバー
Dim apintRecCnt			'検索データ総数
Dim apintSearchHoko		'検索方向
	
Dim aplngShiiresakiCd	'業者CD
Dim apstrSearchDayFrom	'精算仕入日FROM
Dim apstrSearchDayTo	'精算仕入日TO
Dim aplngKigyoCd		'企業CD
Dim aplngTenpoCd		'店舗CD
Dim apintTenpoKbn		'店舗区分
Dim apintDenpyo			'伝票種類
Dim aplngDenpyoNo       '伝票番号

Dim apstrSessionID		'ｾｯｼｮﾝID
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apintPhase          'フェーズ(1:発行 2:再発行 3:プレビュー)
		
	'メイン
	call Main
	call csChkChgVal("frmMeisai.chkSentaku")

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2002/08/28 Ver 001 版数を001とする  by 山村
'*            : Rev 15.7.8 本番との差異を反映 by 高木
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	if Not(cfConnectDatabase) then 
		agintError=99
		call asDisplayMsg
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	apintPhase = Request("hidPhase")				    'フェーズ(1:発行 2:再発行 3:プレビュー)
	aplngShiiresakiCd = Request("selShiiresaki")		'仕入先CD
	apstrSearchDayFrom = cfFormatDate(Request("TaishoFrom_Year"),Request("TaishoFrom_Month"),Request("TaishoFrom_Day"))	'精算仕入日FROM
	apstrSearchDayTo = cfFormatDate(Request("TaishoTo_Year"),Request("TaishoTo_Month"),Request("TaishoTo_Day"))		'精算仕入日TO
	aplngKigyoCd = Session("wk_ComCd")					'企業CD
	aplngTenpoCd = Request("selTenpo")					'店舗CD
	apintTenpoKbn = Request("hidTenpoKbn")				'店舗区分
	apintDenpyo = Request("hidDenpyo")					'伝票種類
	aplngDenpyoNo = Request("txtDenpNo")                '伝票番号
	
	'システム日付取得(yyyy/mm/dd hh:mm:dd)
	if CStr(Request("hidSessionId")) = "" then
		apstrSessionID = Session.SessionID
	else
		apstrSessionID = Request("hidSessionId")
	end if
	if CStr(Request("hidSysTime")) = "" then
		apstrSysDate = cfSetDatetime()
	else
		apstrSysDate = Request("hidSysTime")
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	select case CStr(apintPhase)
	case "2" '再発行
		call afInsertData
		call afGetData
	case "3" 'プレビュー
		call afUpdateData
		call afGetData
	end select
	
    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>
<%
sub afInsertData()
'************************************************************************
'*  関数名　　: sub afInsertData()
'*  版数　　　: 001
'*  機能概要　: 仕入伝票よりワークデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/03/21 Ver 10.3.21 新規作成 by M.Iiduka
'*            : Rev 18.11.12 【保守対応】返品_納品明細書　タイムアウトエラー対応(help-3391) ログ詳細出力追加 by tamura
'************************************************************************
Dim xSql
Dim xCnt

	xCnt = 0

	On error Resume next
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	if Not(afWorkInsertSql(Request("radDenpKbn"),2,xSql)) then 
		Call csOutputLogTxt(Err.Number, "afInsertData(meisai.asp)内afWorkInsertSql:SQL分作成失敗 " & Err.Description, "Error", "gjr080")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit sub
	end if

	objConn.execute xSql,xCnt
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsertData:" & err.Description & "【SQL】" & xSql, "Error","gsr140")
		call asMsgHTML(99)
		exit sub
	end if	

end sub
%>
<%
sub afUpdateData()
'************************************************************************
'*  関数名　　: sub afUpdateData()
'*  版数　　　: 001
'*  機能概要　: 選択ﾌﾗｸﾞの更新（選択された伝票のﾌﾗｸﾞ=1）
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/03/21 Ver 10.3.21 新規作成 by M.Iiduka
'************************************************************************
Dim xSql
Dim agArrayDenpyo
Dim xRow

	On error Resume next
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	agArrayDenpyo = Split(Request("chkSentaku"),",") '選択伝票番号

	xSql = "UPDATE SVJ_売上伝票 SET 選択ﾌﾗｸﾞ=0"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afUpdateData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gsr140")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit sub
	end if
	
	xSql = "UPDATE SVJ_売上伝票 SET 選択ﾌﾗｸﾞ=1"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	For xRow = 0 To CInt(ubound(agArrayDenpyo,1))
		'最初
		if xRow = 0 then
			xSql = xSql & " AND ("
		else
			xSql = xSql & " OR"
		end if
		
		'選択伝票を特定
		xSql = xSql & " (企業CD = " & Left(Trim(agArrayDenpyo(xRow)),8)
		xSql = xSql & "   AND 伝票番号 = " & Right(Trim(agArrayDenpyo(xRow)),8) & ")"			
		
		'最後
		if xRow = CInt(ubound(agArrayDenpyo,1)) then
			xSql = xSql & ")"
		end if
	Next
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afUpdateData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gsr140")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit sub
	end if

end sub
%>
<%
sub afGetData()
'************************************************************************
'*  関数名　　: afGetData()
'*  版数　　　: 001
'*  機能概要　: 仕入伝票よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2002/08/28 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2006/12/06 Ver 002 出力条件変更およびWKを使用するように変更  by 山村
'*  　　　　　: 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
'************************************************************************
Dim xSql
Dim xResult
	
on error resume next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = " SELECT"
	xSql = xSql & " 伝票番号"
	xSql = xSql & ",売上日"
	xSql = xSql & ",店舗名"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",仕入先名"
	xSql = xSql & ",伝票区分"
	xSql = xSql & ",伝票合計金額"
	xSql = xSql & ",選択ﾌﾗｸﾞ"
	xSql = xSql & " FROM SVJ_売上伝票"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql &   " AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 伝票番号"
	xSql = xSql & ",売上日"
	xSql = xSql & ",店舗名"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",仕入先名"
	xSql = xSql & ",伝票区分"
	xSql = xSql & ",伝票合計金額"
	xSql = xSql & ",選択ﾌﾗｸﾞ"
	xSql = xSql & " ORDER BY 売上日,伝票番号"
	
	'検索データの取得
	'cfMkArraySearchData(SQL文、検索結果レコード数、結果格納配列、データベース接続解除）
	xResult = cfMkArraySearchData(xSQL,apintRecCnt,apstrSearchData,false)

	select case xResult
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asMsgHTML(1)
	'他ユーザからのデータ削除時の処理
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetData:" & err.Description, "Error","gsr140")
		call asMsgHTML(99)
	'HTML文作成
	case else
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

		call asEditHTML
	end select
	
end sub
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2002/08/28 Ver 001 版数を001とする  by 山村
'*            : Rev 15.7.8 本番との差異を反映 by 高木
'************************************************************************
Dim xIdx
Dim xChecked

Const CON_DENPNO = 0
Const CON_SEISANDAY = 1
Const CON_TENPONM = 2
Const CON_BUMONNM = 3
Const CON_SHIIRENM = 4
Const CON_DENPKBN = 5
Const CON_SHIIREKIN = 6
Const CON_SENTAKUFLG = 7

	
	'HTML作成
%>
<script Language="JavaScript">
<!--

function afSetCnt(){
	var apintCnt
		
	apintCnt = 0
	if (frmMeisai.chkSentaku.length == null) {
		if (frmMeisai.chkSentaku.checked == true) {
			apintCnt=1;
		}
	}else{
		for (var i = 0;i<=<%=ubound(apstrSearchData,2)%>;i++){
			if (frmMeisai.chkSentaku[i].checked == true){
				apintCnt = apintCnt + 1
			}
		}		
	}
		
	if (apintCnt==0){
		alert("出力明細を選択してください")
		return false;
	}else{
		frmMeisai.hidMeisaiCnt.value = apintCnt
		return true;
	}
}		
//-->
</script>
<body onUnload="asWindowChk();" onload="if(<%=CStr(apintPhase)%>=='3'){asOpenRpt();}else{ajPrevOn();}">
	<center>
	<form action="crw.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="770">
	<tr>
		<td width="20%" align="center">
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1">
		<tr>
			<td>
				<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);"></td>
			<td>
				<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);"></td>
			<td>
				<input type="button" value="プレビュー" name="btnUp" style="WIDTH: 75px" width="75" onclick="if(afSetCnt())afPreview();"></td></tr>
			<input type="hidden" name="hidSessionId" value="<%=apstrSessionID%>">	
			<input type="hidden" name="hidSysTime" value="<%=apstrSysDate%>">		
		</table></td></tr>
	</table>
		
	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = PURCHASE_TABLE_TITLE %>">
		<td width="30px" height="14px" align="center">
			<font color="white">出力</font></td>
		<td width="60px" height="14px" align="center">
			<font color="white">伝票№</font></td>
		<td width="30px" height="14px" align="center">
			<font color="white">区分</font></td>
		<td width="70px" height="14px" align="center">
			<font color="white">精算仕入日</font></td>
		<td width="180px" height="14px" align="center">
			<font color="white">店舗名</font></td>
		<td width="140px" height="14px" align="center">
			<font color="white">部門名</font></td>
		<td width="195px" height="14px" align="center">
			<font color="white">仕入先名</font></td>
		<td width="70px" height="14px" align="center">
			<font color="white">仕入金額</font></td></tr>
			
		<%
		for xIdx=0 to ubound(apstrSearchData,2)
			select case cstr(apstrSearchData(CON_DENPKBN,xIdx))
			case "0"
				apstrSearchData(CON_DENPKBN,xIdx) = "　"
			case "1"
				apstrSearchData(CON_DENPKBN,xIdx) = "返品"
			case "3"
				apstrSearchData(CON_DENPKBN,xIdx) = "値引"
			end select
			
			if cstr(apstrSearchData(CON_SENTAKUFLG,xIdx)) = 1 then
				xChecked = "checked"
			else
				xChecked = ""
			end if
			%>
			<tr height="10px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<!--出力-->
				<td align="center">
					<input name="chkSentaku" type="checkbox" value="<% = right("00000000" & aplngKigyoCd,8) & right("00000000" & apstrSearchData(CON_DENPNO,xIdx),8) %>" <%=xChecked%>>
				</td>
				<!--伝票№-->
				<td align="right" nowrap><%= apstrSearchData(CON_DENPNO,xIdx) %></td>
				<!--伝票区分-->
				<td align="center" nowrap><%= apstrSearchData(CON_DENPKBN,xIdx) %></td>
				<!--精算仕入日-->
				<td align="center" nowrap><%= right(apstrSearchData(CON_SEISANDAY,xIdx),5) %></td>
				<!--店舗名-->
				<td align="left" nowrap><%= cfSetSpace(apstrSearchData(CON_TENPONM,xIdx)) %></td>
				<!--部門名-->
				<td align="left" nowrap><%= cfSetSpace(apstrSearchData(CON_BUMONNM,xIdx)) %></td>
				<!--仕入先名-->
				<td align="left" nowrap><%= cfSetSpace(apstrSearchData(CON_SHIIRENM,xIdx)) %></td>
				<!--出荷金額-->
				<td align="right" nowrap><%= formatnumber(apstrSearchData(CON_SHIIREKIN,xIdx),0) %></td>
			</tr>
			<%
		next
		%>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="selShiiresaki" value="<%=aplngShiiresakiCd%>">		<!--業者CD-->
		<input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">					<!--店舗CD-->
		<input type="hidden" name="hidHakkoKbn" value="1">								<!--発行区分-->		
		<input type="hidden" name="hidSeisanbiF" value="<%=apstrSearchDayFrom%>">		<!--精算仕入日FROM-->
		<input type="hidden" name="hidSeisanbiT" value="<%=apstrSearchDayTo%>">			<!--精算仕入日TO-->
		<input type="hidden" name="hidMeisaiCnt">										<!--明細カウント-->
	</table>
	</form>
	</center>

</body>
</html>

<%
	
end sub
%>

<%
Sub asMsgHTML(pMsgCd)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2002/08/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "検索データがありませんでした"
	case 99
		xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'HTML作成
	%>
	<body onload="ajPrevOn();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center><font color="red">
				<strong><%=xMsg%></strong></font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
	<%
end sub
%>
