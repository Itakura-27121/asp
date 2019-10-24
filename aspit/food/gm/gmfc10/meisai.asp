<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai_title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/07/04 Ver 001 版数を001とする  by 安倍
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
	// 企業名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidKigyouNm","企業名" %>
	// 企業名称文字数チェック
	<% csChkLength "document.frmKakunin.hidKigyouNm","50" %>

	//配送パターンCDブランクチェック
	<% csIsBlank "document.frmKakunin.hidDeliverCd","配送パターンコード" %>
	//配送パターンCDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidDeliverCd" %>
	//配送パターンCD数値チェック
	<% csIsCode "document.frmKakunin.hidDeliverCd" %>
	//配送パターン名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidDeliverNm","配送パターン名称" %>
	//配送パターン名称文字数チェック
	<% csChkLength "document.frmKakunin.hidDeliverNm",20 %>	
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//ブランクチェック,
	if (afChkKakunin()==false){return false};
	return true;
}

// 企業名称の取得
function afSendKigyouNm()
{
	// 現在企業名セレクトボックスで選択中の表示項目を企業名として設定
	document.frmKakunin.hidKigyouNm.value = document.frmKakunin.hidKigyouCd[document.frmKakunin.hidKigyouCd.selectedIndex].text;
}

//-->
</script>
<%

Dim aglngDeliverCd		'配送パターンCD
Dim agstrDeliverNm		'配送パターン名称
Dim aglngKigyouCd		'企業CD
Dim agstrData()			'結果データ
Dim agintPhase			'ﾌｪｰｽﾞ
Dim aglngStockingCd		'仕入先コード

Dim agstrKigyouList()	' 対象企業検索結果リスト
Dim aglngkigyouCount	' 対象企業検索結果件数
Dim agstrResultFlg		' 検索結果フラグ
	
	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase

	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase
	
	'仕入先CD
	aglngStockingCd = Session("wk_ComCD")
	'配送パターンCD
	aglngDeliverCd = Request("hidDeliverCd")
	'配送パターン名称
	agstrDeliverNm = Request("hidDeliverNm")
	'企業CD
	aglngKigyouCd = Request("hidKigyouCd")
	'ﾌｪｰｽﾞ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
		Case 0
			'明細表示
			if Not(afGetMeisai) then exit sub
			call asMeisaiHTML()
		Case 1
			'更新キャンセル時表示
			call asMeisaiHTML
		Case 2,3,4
			'新規登録
			call asNewHTML
		Case 7
			'データ削除終了
			call asDelHTML
		Case 8
			'データ登録終了
			call asTourokuHTML
		Case 9
			'データ更新終了
			if Not(afGetMeisai) then exit sub
			call asKoushinHTML
	End select
End sub
%>



<%
function afGetMeisai()
'************************************************************************
'*  関数名　　: afGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 配送ﾊﾟﾀｰﾝ名称データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisai=false
	
	xSql = "SELECT 配送パターン名称 FROM M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 仕入先CD=" & aglngStockingCd
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & aglngDeliverCd
	xSql = xSql & " AND 企業CD = " & Request("hidKigyouCd")
	
	select case cfMkArraySearchData(xSql,xCnt,agstrData,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetMeisai=true
	
end function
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
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
	Dim xSql

	if cint(agintPhase)=0 then
		agstrDeliverNm = agstrData(0,0)	'配送パターン名称
	end if

	' 対象企業名称取得クエリを作成
	xSql = "SELECT M_企業.企業名称 FROM M_企業 "
	xSql = xSql & " WHERE M_企業.企業CD = ( "
	xSql = xSql & " SELECT M_仕入先配送ﾊﾟﾀｰﾝ.企業CD FROM M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = " & aglngStockingCd
	xSql = xSql & " AND M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = " & aglngDeliverCd
	xSql = xSql & " AND M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = " & aglngKigyouCd & " )"

	' クエリを実行して検索結果を取得
	agstrResultFlg = cfMkArraySearchData(xSql, aglngkigyouCount, agstrKigyouList, False)

	select case agstrResultFlg
		case SQL_DATA_NONE, SQL_DATA_DEL
			' 対象データ未発見時処理
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
			' DBエラー発生時処理
			call asDisplayMsg(99)
			exit sub
	end select
	
%>
<body OnLoad="frmKakunin.hidDeliverNm.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
			<table width="500px" ALIGN="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<!-- 企業名表示ラベル作成 -->
				<tr height="23px">
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業名</font>
					</td>
					<td nowrap width="350px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<label><% = agstrKigyouList(0,0) %></label>
						<!-- 企業名称を保持 -->
						<input type="hidden" name="hidKigyouNm" value="<% = agstrKigyouList(0,0) %>">
						<!-- 企業CDを保持 -->
						<input type="hidden" name="hidKigyouCd" value="<% = aglngKigyouCd %>">
					</td>
				</tr>
				<!-- コード(配送パターンCD)表示ラベル作成 -->
				<tr height="23px">
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">コード</font>
					</td>
					<td nowrap width="350px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<label><% = aglngDeliverCd %></label>
						<!-- 配送パターンCDを保持 -->
						<input type="hidden" name="hidDeliverCd" value="<% = aglngDeliverCd %>">
					</td>
				</tr>
				<!-- 共通HTML作成処理 -->
				<%	call asCommonHTML()	%>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr>
				<td>
					<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
							 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1">
				</td>
				<td>
					<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</td>
				<td>
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();"
					id="button2" name="button2">
				</td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="btnCopyAdd"
					onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;if (afChkShinki()){frmKakunin.submit();}">
				</td>
			</tr>
			</table>
		</form>
		</td>
	</tr>
	</table>
</body>
</html>

<%
end sub
%>

<%
Sub asNewHTML()
'************************************************************************
'*  関数名　　: asNewHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
'HTML作成
	Dim xSql

	' 対象企業名称取得クエリを作成
	xSql = "SELECT M_企業.企業CD, M_企業.企業名称 FROM M_企業 "
	xSql = xSql & " WHERE M_企業.企業CD IN ( "
	xSql = xSql & " SELECT M_企業選択.企業CD FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & aglngStockingCd
	xSql = xSql & " ) ORDER BY M_企業.企業CD ASC "

	' クエリを実行して検索結果を取得
	agstrResultFlg = cfMkArraySearchData(xSql, aglngkigyouCount, agstrKigyouList, False)

	select case agstrResultFlg
		case SQL_DATA_NONE, SQL_DATA_DEL
			' 対象データ未発見時処理
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
			' DBエラー発生時処理
			call asDisplayMsg(99)
			exit sub
	end select

	if aglngKigyouCd = "" Then
		' 企業CDを取得
		aglngKigyouCd = agstrKigyouList(0,0)
	end if
%>
<body OnLoad="frmKakunin.hidKigyouCd.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table width="500px" ALIGN="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<!-- 企業名リストボックスHTML作成 -->
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業名</font>
					</td>
					<td nowrap width="350px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="KigyoCdList" name="hidKigyouCd" style="HEIGHT: 22px; WIDTH: 260px">
						<%
							' リストボックス作成処理 
							call csMakeList(agstrKigyouList, 0, 1, aglngKigyouCd, False, aglngkigyouCount)
						%>
						</select>
						<input type="hidden" name="hidKigyouNm">
					</td>
				</tr>
				<!-- コード(配送パターンCD)インプットボックス作成 -->
				<tr height="23px">
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">コード</font>
					</td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidDeliverCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 40px" maxlength="4" value="<%=aglngDeliverCd%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
					</td>
				</tr>
				<!-- 共通HTML作成処理 -->
				<%	call asCommonHTML()	%>
			</table>
			<p>
			<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				<td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" id="button1"
					name="btnTouroku" onclick="afSendKigyouNm();frmKakunin.hidPhase.value=8;if (afChkShinki()){frmKakunin.submit();}">
				</td>
				<td nowrap align="center">
					<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput">
				</td>
			</table>
		</form>
		</td>
	</tr>
	</table>		
</body>
</html>

<%
End sub
%>

<%
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
'HTML作成
%>
	<tr height="23px">
		<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送ﾊﾟﾀｰﾝ名称</font>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidDeliverNm" style="HEIGHT: 22px; WIDTH: 260px" value="<%=agstrDeliverNm%>" maxlength="20">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		</td>
	</tr>
<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xSql

	xSql = "UPDATE M_仕入先配送ﾊﾟﾀｰﾝ SET "
	xSql = xSql & " 配送ﾊﾟﾀｰﾝCD = '" & Request("hidDeliverCd") & "'"
	xSql = xSql & ", 配送ﾊﾟﾀｰﾝ名称 = '" & agstrDeliverNm & "'"
	xSql = xSql & ", ﾕｰｻﾞID = '" & Session("LogonID")  & "'"
	xSql = xSql & ", 更新日付 = '" & cfSetDatetime()  & "'"
	xSql = xSql & " WHERE 仕入先CD = " & aglngStockingCd
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = " & aglngDeliverCd 
	xSql = xSql & " AND 企業CD = " & Request("hidKigyouCd")

	objConn.execute xSql

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(6)
	end if
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍	
'************************************************************************
Dim xSql

On error resume next

	xSql = " DELETE FROM M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 仕入先CD = " & aglngStockingCd
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = " & aglngDeliverCd 
	xSql = xSql & " AND 企業CD = " & Request("hidKigyouCd")
	
	objConn.execute xSql
	if err<>0 then
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xSql,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if

End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

on error resume next

	xSql = "SELECT M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 FROM M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = " & Request("hidKigyouCd")
	xSql = xSql & " AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = " & aglngStockingCd
	xSql = xSql & " AND M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = " & aglngDeliverCd

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit sub
	case SQL_SUCCESS
	'検索データ無し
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
		<center><font color="red"><strong>コード「<% = aglngDeliverCd %>」は登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="hidDeliverCd" value="<% = aglngDeliverCd %>">
			<input type="hidden" name="hidDeliverNm" value="<% = agstrDeliverNm %>">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
		</form>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
		exit sub
	case else
	end select

	xSql = "INSERT INTO M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " (企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称,ﾕｰｻﾞID,更新日付) "
	xSql = xSql & " VALUES ( "
	xSql = xSql & Request("hidKigyouCd")
	xSql = xSql & "," & aglngStockingCd
	xSql = xSql & "," & aglngDeliverCd
	xSql = xSql & ",'" & agstrDeliverNm & "'"
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetDateTime() & "')"

	objConn.execute xSql

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if
	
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
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "コード「" & aglngDeliverCd & "」は、ユーザにより<BR>すでにデータが削除されています"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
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
			</center>
		</td>
	</tr>
	</table>
</body>
	
</html>

<% 
End sub
%>




