<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : pattern.asp
'*  版数　　　　　: 001
'*  機能概要　　　: DLパターン選択
'*  備考　　　　　:
'*  更新履歴　	  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*				  : 2010/07/12 Rev 10.7.12 項目名出力・食材情報を追加　by 神田
'*				  :						   検索条件をhidden項目として追加　by 神田
'*				  : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//パターン明細用サブウィンドウを開く
var apPatternSubWin;
function asPatternMeisaiWindowOpen(xPatternID,xKensaku)
{
var url
var xPrm
var option
	ajPatternWindowChk();
	xPrm ="hidPatternID=" + xPatternID
	if (xPatternID!=undefined){	
		url = 'patternTop.asp?' + xPrm + '&'
	}else{	
		url = 'patternTop.asp' + '?'
	}
	
	url = url + 'hidKensakuJouken=' + xKensaku
	option = 'top=0,left=0,width=1015,height=768,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	
	apPatternSubWin = window.open(url,'PatternWin',option)
}
/*
//画面ｳｲﾝﾄﾞｳを閉じる
function ajPatternWindowChk()
{
	if (apPatternSubWin==null){
		return true;	}
	if (apPatternSubWin.closed){
		return true;
	}else{
		apPatternSubWin.close();}
}
*/

//Pattern入力画面へ
/*
var apPatSubWin;

function asPatWindowOpen(xCreateData,xShoriTblflg,xPatternID)
{
var url
var xPrm
var option
	ajPatWindowChk();
	xPrm ="hidCreateData=" + xCreateData + "&hidShoriTblflg=" + xShoriTblflg + "&hidPatternID=" + xPatternID
	url = 'update_pattern.asp?' + xPrm
	option = 'top=0,left=0,width=550,height=400,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	apPatSubWin = window.open(url,'PatWin',option)
}
*/
/*
//画面ｳｲﾝﾄﾞｳを閉じる
function ajPatWindowChk()
{
	if (apPatSubWin==null){
		return true;	}
	if (apPatSubWin.closed){
		return true;
	}else{
		apPatSubWin.close();}
}
*/

//削除ﾎﾞﾀﾝ押下時処理
function asjDelClick(jPatternID)
{
	document.frmDelete.hidPatternID.value = jPatternID;
	document.frmDelete.hidDeletephase.value = 'True';
}

-->
</script>
</head>
<%

Dim xSql
Dim agstrItemNumber
Dim agstrItemInfo()
Dim apstrResult
Dim xIdx

call main()

sub main()



	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "main(pattern.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if

	'消去フェイズの際は選択したDLパターン削除
	if Request("hidDeletephase") = "True" then
		if afDeletePattern =false then
			call asDisplayMsg(99)
			call cfCloseDatabase
			exit Sub
		end if
	end if

	'M_FDB商品情報条件設定_ﾊﾟﾀｰﾝからDLパターンを取得
	xSql = " SELECT パターン名,"
	xSql = xSql & " ファイル形式,"
	xSql = xSql & " 出力形式,"
	xSql = xSql & " 商品情報ファイル名,"
	xSql = xSql & " ITF情報ファイル名,"
	xSql = xSql & " 内訳情報ファイル名,"
	xSql = xSql & " 画像添付ファイル情報ファイル名,"
	xSql = xSql & " 画像ファイル名出力パターン,"
	xSql = xSql & " パターンID,"
	xSql = xSql & " 項目名出力フラグ,"
	xSql = xSql & " 食材情報ファイル名"
	xSql = xSql & " FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
	xSql = xSql	& " Where 企業CD = " & Session("wk_ComCD")
	if Session("wk_ComType") = 4 then
		xSql = xSql	& " and 企業区分 = 3"
	else
		xSql = xSql	& " and 企業区分 = " & Session("wk_ComType")
	end if
	xSql = xSql & " ORDER by ファイル形式,出力形式,パターン名 "
	apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
	if apstrResult = SQL_NG then
		'■エラーログ■
		Call csOutputLogTxt(err.number, "main(pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit Sub
	end if
	
	call cfCloseDatabase

%>
	<body onload="ajPatternWindowChk();ajPatWindowChk();top.fraCommand.asjKensakuBtnDisabled('false');" onunload="ajPatternWindowChk();ajPatWindowChk();">
	<%'■新規作成用form■%>	
	<table valign="bottom" border="0" align="center" width="1000px">
		<tr>
			<td align="left" style="font-size:30" width="1000px">
				<strong>||パターン一覧</strong>
			</td>
			<td align="right" valign="bottom">
				<input type="button" value="新規追加" onclick="asPatternMeisaiWindowOpen('<%=""%>',<%=Request("hidKensakuJouken")%>);">
			</td>
		</tr>
	</table>
	<table border="1" align="center" bordercolor="black" width="1000px">
		<tr>
			<td align="center"  class="tdHead font01"><nobr>ﾊﾟﾀｰﾝ名</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>ﾌｧｲﾙ<br>形式</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>出力<br>形式</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>項目名</nobr>出力</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>商品情報</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>ITF情報</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>内訳情報</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>画像添付ﾌｧｲﾙ情報</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>画像ﾌｧｲﾙ名<br>出力ﾊﾟﾀｰﾝ</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>食材情報</nobr></td>
			<td align="center"  class="tdHead font01"><nobr>削除</nobr></td>
		</tr>
		<%for xIdx = 0 to agstrItemNumber-1%>
			<tr>
				
				<td align="left" width ="160px"  class="tdData" style="word-break:break-all;font-size:13">
				<%'修正用link%>
				
				<a href="javascript:asPatternMeisaiWindowOpen('<%=agstrItemInfo(8,xIdx)%>',<%=Request("hidKensakuJouken")%>);">
					<nobr><%=agstrItemInfo(0,xIdx)%></nobr>
				<a>
				</td>
				<td align="center" width ="35px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%if agstrItemInfo(1,xIdx) ="0" then%>
					CSV
					<%else%>
					DAT
					<%end if%></nobr>
				</td>
				<td align="center" width ="35px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%if agstrItemInfo(2,xIdx) ="0" then%>
					手動
					<%elseif agstrItemInfo(2,xIdx) ="1" then%>
					自動
					<%else%>
					定期
					<%end if%></nobr>
				</td>
				<td align="center" width ="60px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%if CInt(agstrItemInfo(9,xIdx)) = 0 then%>
					無
					<%else%>
					有
					<%end if%></nobr>
				</td>
				<td align="left" width ="160px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%=agstrItemInfo(3,xIdx)%></nobr>
				</td>
				<td align="left" width ="160px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%=agstrItemInfo(4,xIdx)%></nobr>
				</td>
				<td align="left" width ="160px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%=agstrItemInfo(5,xIdx)%></nobr>
				</td>
				<td align="left" width ="160px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%=agstrItemInfo(6,xIdx)%></nobr>
				</td>
				<td align="left" width ="87px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%if agstrItemInfo(7,xIdx) ="0" then%>
					コード
					<%elseif agstrItemInfo(7,xIdx) ="1" then%>
					コード＋商品名
					<%elseif agstrItemInfo(7,xIdx) ="9" then%>
					出力しない
					<%end if%></nobr>
				</td>
				<td align="left" width ="160px"  class="tdData" style="word-break:break-all;font-size:13">
					<nobr><%=agstrItemInfo(10,xIdx)%>&nbsp</nobr>
				</td>
				<td align="center" width ="40px"  class="tdData">
					<input type="button" value="削除" onclick="if(window.confirm('削除してもよろしいですか？')){asjDelClick(<%=agstrItemInfo(8,xIdx)%>);document.frmDelete.submit();}">
				</td>
			</tr>
		<%next%>
		</table>
		<%'■削除用form■%>
		<form action="pattern.asp" name="frmDelete" method="post" target="_self">
			<input type="hidden" name="hidPatternID">
			<input type="hidden" name="hidDeletephase">
			<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>">
		</form>
	</body>
</html>
<%end sub%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません<br>(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 1
		apstrMsg = "登録が完了しました。"
	case 2
		apstrMsg = "一時設定が完了しました。"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body onload="top.fraCommand.asjKensakuBtnDisabled('false');">
<br><br>
<form target="fraMeisai" id=form1 name=form1>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="200px">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</form>
</body>
</html>
<% 
End sub
%>
<%
function afDeletePattern
'************************************************************************
'*  関数名　　: afDeletePattern
'*  版数　　　: 001
'*  機能概要　: パターン消去
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************
afDeletePattern = false

	objConn.BeginTrans
	'パターン
	xSql = " Delete from M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
	xSql = xSql	& " where パターンID = " & Request("hidPatternID")
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'■マスターログ■
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'■エラーログ■
		Call csOutputLogTxt(err.number, "main(pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans
		exit function
	End If
	
	'明細
	xSql = " Delete from M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細 "
	xSql = xSql	& " where パターンID = " & Request("hidPatternID")
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'■マスターログ■
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'■エラーログ■
		Call csOutputLogTxt(err.number, "main(pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans
		exit function
	End If

    'ﾊﾟﾀｰﾝ公開設定
	xSql = " Delete from M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定 "
	xSql = xSql	& " where パターンID = " & Request("hidPatternID")
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'■マスターログ■
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.CommitTrans	
	Else
		'■エラーログ■	
		Call csOutputLogTxt(err.number, "main(pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans		
		exit function
	End If        

afDeletePattern = true

End function
%>