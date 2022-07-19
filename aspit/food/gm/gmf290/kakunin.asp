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
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_ﾒﾆｭｰ部門のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*                : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*                : Rev 22.7.15 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水         
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD

	Dim agintGyotaiCd		'業態CD
	Dim agintBumonCd		'ﾒﾆｭｰ部門CD
	
	Dim agblnBumonxDp		'部門ｾﾚｸﾄﾎﾞｯｸｽ表示時判別
	
	
	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	
	'ﾌｨｰﾙﾄﾞ用変数
	agintGyotaiCd = Request("selGyotaiCd")	'業態CD
	agintBumonCd = Request("txtBumonCd")	'ﾒﾆｭｰ部門CD
	
	agblnBumonxDp = afDispBumonx(Request("hidPhase"))
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red"><strong>以下の内容を削除しますか？</strong></font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red"><strong>以下の内容を登録しますか？</strong></font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red"><strong>以下の内容で更新しますか？</strong></font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
	End select

	call asEditHTML

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 22.7.15 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水         
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="370px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("selGyotaiCd") %></label>
				<input type="hidden" name="selGyotaiCd" value="<% = Request("selGyotaiCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGyotaiNm") %></label>
				<input type="hidden" name="hidGyotaiNm" value="<% = Request("hidGyotaiNm") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtBumonCd") %></label>
				<input type="hidden" name="txtBumonCd" value="<% = Request("txtBumonCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidBumonNm") %></label>
				<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGroupNm") %></label>
			<input type="hidden" name="selGroupCd" value="<% = Request("selGroupCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">販売チャネル</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidMgHanbaichNm") %></label>
			<input type="hidden" name="hidMgHanbaichCd" value="<% = Request("hidMgHanbaichCd") %>"></td></tr>

	<% if agblnBumonxDp = True then %> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidBumonxNm") %></label>
			<input type="hidden" name="selBumonxCd" value="<% = Request("selBumonxCd") %>"></td></tr>
	<% end if %>

	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(frmKoushin.hidMgHanbaichCd.value == 'NOSELECT'){frmKoushin.hidMgHanbaichCd.value=0;};
                                                                                                           frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 22.7.15 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水         
'************************************************************************

on error resume next

	afTourokuChk = true
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("selGyotaiCd")  & " AND ﾒﾆｭｰ部門CD = " & Request("txtBumonCd")
	objRS.Open xStr,objConn

	if err<>0 then
		call csOutputLogTxt(Err.Number, "afTourokuChk(kakunin.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asErrorHTML
		exit function
	end if

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>ﾒﾆｭｰ部門ｺｰﾄﾞ「<% = Request("txtBumonCd") %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="selGyotaiCd" value="<% = Request("selGyotaiCd") %>">
					<input type="hidden" name="txtBumonCd" value="<% = Request("txtBumonCd") %>">
					<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>">
                    <input type="hidden" name="hidMgHanbaichCd" value="<% = Request("hidMgHanbaichCd") %>">
					<input type="hidden" name="selGroupCd" value="<% = Request("selGroupCd") %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afKoushinChk = true
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("selGyotaiCd") & " AND ﾒﾆｭｰ部門CD = " & Request("txtBumonCd")
	objRS.Open xStr,objConn

	if err<>0 then
		call csOutputLogTxt(Err.Number, "afKoushinChk(kakunin.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asErrorHTML
		exit function
	end if

	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>ﾒﾆｭｰ部門ｺｰﾄﾞ「<% = Request("txtBumonCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>

<%
function afDispBumonx(apintMode)
'************************************************************************
'*  関数名　　: afDispBumonx() 
'*  機能概要　: 部門ｾﾚｸﾄﾎﾞｯｸｽの表示設定
'*  引数　　　: apintMode 削除(=7),新規(=8),更新(=9)
'*  戻り値　　: True 表示, False 非表示, SQL_NG 異常終了
'*  備考　　　:
'*  更新履歴　: Rev 13.7.18 部門追加対応(アイビー) by 森川
'************************************************************************
on error resume next

	afDispBumonx = False
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'M_在庫コントロールチェック
	xStr = "SELECT 部門別売上使用区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 部門別売上使用区分 = 1"
	objRS.Open xStr,objConn
	
	'Dbエラー時処理
	if err<>0 then
		call csOutputLogTxt(Err.Number, "afDispBumonx(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		afDispBumonx = SQL_NG
		exit function
	end if
	
	'データ無し処理
	if objRS.EOF then	
		objRS.close
		exit function
	end if
	
	objRS.close	
	
	'部門別売上使用区分を使用する場合
			
	'M_部門 SQL
	xStr = ""
	xStr = xStr & " SELECT "
	xStr = xStr & "       M_部門.部門CD "
	xStr = xStr & "     , M_部門.部門名称  "
	xStr = xStr & " FROM "
	xStr = xStr & "     M_部門  "
	xStr = xStr & " WHERE "
	xStr = xStr & "     M_部門.企業CD =" & aglngKigyoCd
	xStr = xStr & "     AND M_部門.終了日付  > '" & Date & "'"
	'更新時
	if apintMode = 0 or apintMode = 1 or apintMode = 7 or apintMode = 9 then
		xStr = xStr & " UNION  "
		xStr = xStr & " SELECT "
		xStr = xStr & "       M_部門別売上設定.部門CD "
		xStr = xStr & "     , M_部門.部門名称  "
		xStr = xStr & " FROM "
		xStr = xStr & "     M_部門別売上設定  "
		xStr = xStr & "     LEFT JOIN M_部門  "
		xStr = xStr & "         ON M_部門.企業CD = M_部門別売上設定.企業CD  "
		xStr = xStr & "         AND M_部門.部門CD = M_部門別売上設定.部門CD  "
		xStr = xStr & " WHERE "
		xStr = xStr & "     M_部門別売上設定.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND "
		xStr = xStr & " 	M_部門別売上設定.業態CD = " & agintGyotaiCd
		xStr = xStr & " AND "
		xStr = xStr & " 	M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
	end if
	xStr = xStr & " ORDER BY "
	xStr = xStr & "     部門CD "

			
	'SQL実行
	objRs.Open xStr,objConn
			
	'Dbエラー時処理
	if err<>0 then
		call csOutputLogTxt(Err.Number, "afDispBumonx(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		afDispBumonx = SQL_NG
		exit function
	end if
	
	'データ無し処理
	if objRS.EOF then
		objRS.close	
		'データベース接続解除
		call cfCloseDatabase
		exit function		
	end if
	
	'データ在り処理
	afDispBumonx = True
					
	objRS.close
	'データベース接続解除
	call cfCloseDatabase
		
		
			
End function

%>