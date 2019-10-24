<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai_koguchi.asp
'*  版数        : 001
'*  機能概要    : 小口仕入先マスタの明細画面を作成
'*  備考        :
'*  更新履歴　　　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngKigyoCd					'企業ＣＤ
	Dim aglngKoguchiShiiresakiCd		'小口仕入先コード
	Dim agstrKoguchiShiiresakiNm		'小口仕入先名称

	Dim agintPhase				'ﾌｪｰｽﾞ
	Dim agblnResultFlg			'検索結果
	Dim aglngRecCnt				'更新件数
	
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	'ﾌｨｰﾙﾄﾞ設定
	aglngKoguchiShiiresakiCd = Request("hidKoguchiShiiresakiCd")	'小口仕入先コード
	agstrKoguchiShiiresakiNm = Request("hidKoguchiShiiresakiNm")	'小口仕入先名称
	
	'フェーズ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{
	//小口仕入先名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidKoguchiShiiresakiNm","小口仕入先名称" %>
	//小口仕入先名称文字数チェック
	<% csChkLength "document.frmKakunin.hidKoguchiShiiresakiNm","50" %>
	
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//小口仕入先CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidKoguchiShiiresakiCd","小口仕入先CD" %>
	//小口仕入先CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidKoguchiShiiresakiCd" %>
	//小口仕入先CD数値チェック
	<% csIsCode "document.frmKakunin.hidKoguchiShiiresakiCd" %>
	//小口仕入先名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidKoguchiShiiresakiNm","小口仕入先名称" %>
	//小口仕入先名称を全角から半角へ変換
	<% csChkLength "document.frmKakunin.hidKoguchiShiiresakiNm","50" %>
	return true;
}
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr =" SELECT 小口仕入先CD, 小口仕入先名称" & _
		  " FROM M_小口仕入先" & _
		  " WHERE 企業CD = " & aglngKigyoCd & _
		  "   AND 小口仕入先CD = " & aglngKoguchiShiiresakiCd
		  
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		aglngKoguchiShiiresakiCd = objRS("小口仕入先CD")
		agstrKoguchiShiiresakiNm = objRS("小口仕入先名称")
		call asMeisaiHTML
	end if
	
	call cfCloseDatabase
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************

Dim apstrEnable
	
	'HTML作成
	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.hidKoguchiShiiresakiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin_koguchi.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="335px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngKoguchiShiiresakiCd %>
						<input type="hidden" name="hidKoguchiShiiresakiCd" value="<% = aglngKoguchiShiiresakiCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先名称</font></td>
					<td noWrap width="225px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKoguchiShiiresakiNm" value="<% = agstrKoguchiShiiresakiNm %>" style="HEIGHT: 22px; WIDTH:160px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidKoguchiShiiresakiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin_koguchi.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="335px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidKoguchiShiiresakiCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right" value="<% = aglngKoguchiShiiresakiCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先名称</font></td>
					<td noWrap width="225px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKoguchiShiiresakiNm" value="<% = agstrKoguchiShiiresakiNm %>" style="HEIGHT: 22px; WIDTH: 160px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
dim xTemp

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="select 小口仕入先CD,小口仕入先名称,ﾕｰｻﾞID,更新日付 from M_小口仕入先" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	objRS.Open xStr,objConn,3,3

	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
	
		on Error Resume next

		objConn.Begintrans

		'データ更新
		xStr ="UPDATE M_小口仕入先 SET" & _ 
		      " 小口仕入先名称='" & agstrKoguchiShiiresakiNm & "'" & _
 		      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 		      ",更新日付='" & cfSetdatetime() & "'" & _
 			  " WHERE 企業CD=" & aglngKigyoCd & _
 			  " AND 小口仕入先CD=" & aglngKoguchiShiiresakiCd

		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			objConn.CommitTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		Else
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
		End If

	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 002
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
	'データベース接続
	call cfConnectDatabase
	
	on Error Resume next

	objConn.Begintrans

	'■小口仕入先マスタ削除
	xStr ="DELETE from M_小口仕入先" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER <> 0 Then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
		exit sub
	End If
	
	'■小口仕入先関連付けマスタ
	xStr ="DELETE from M_小口仕入先商品関連付け" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	
	objConn.execute xStr,aglngRecCnt
	
	If ERR.NUMBER <> 0 Then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
		exit sub
	End If

	objConn.CommitTrans
	'ｴﾗｰﾛｸﾞ
	Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	call asDisplayMsg(3)

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
dim xTemp

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 小口仕入先CD from M_小口仕入先" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close

	on Error Resume next

	objConn.Begintrans

	'データ登録
	xStr ="INSERT INTO M_小口仕入先 (" & _
	      " 企業CD" & _
	      ",小口仕入先CD" & _
	      ",小口仕入先名称" & _
	      ",ﾕｰｻﾞID" & _
	      ",更新日付" & _
		   ") VALUES (" & _
		   "" & aglngKigyoCd & _
		   "," & aglngKoguchiShiiresakiCd & _
		   ",'" & agstrKoguchiShiiresakiNm & "'" & _
		   ",'" & Session("LogonID") & "'" & _
		   ",'" & cfSetdatetime() & "')"
	
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		objConn.CommitTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(2)
	Else
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(92)
	End If

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "小口仕入先コード「" & aglngKoguchiShiiresakiCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "科目マスタが登録されていません"
	case 6
		apstrMsg = "小口仕入先コード「" & aglngKoguchiShiiresakiCd & "」は登録済みです"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
	<% if apintMsgCd = 6 then %>
				<form action="meisai_koguchi.asp" method="post" target="fraMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidKoguchiShiiresakiCd" value="<% = aglngKoguchiShiiresakiCd %>">
					<input type="hidden" name="hidKoguchiShiiresakiNm" value="<% = agstrKoguchiShiiresakiNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
