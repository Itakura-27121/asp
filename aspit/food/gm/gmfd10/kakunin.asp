<%@ Language=VBScript %><% Option Explicit %>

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
'*  機能概要　　　: ﾒﾆｭｰ分類マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2006/06/27 Ver 001 版数を001とする  by T.Tanaka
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
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)	
	Dim aglngKigyoCd			'企業CD
	
	'ﾌｨｰﾙﾄﾞ用変数
	Dim apStrShokuzaiCd		'食材CD
	Dim apStrShokuzaiNm		'食材略称
	Dim apStrShokuZaiKana	'食材ｶﾅ名称
	Dim apLngDaiBunruiCd	'大分類CD
	Dim apLngChuBunruiCd	'中分類CD
	Dim apLngChoriCd		'調理単位
	Dim apLngStandardPrice	'標準単価
	Dim apStrDaiBunruiNm
	Dim apStrChuBunruiNm
	Dim apStrChoriTaniNm
	
	'メイン
	call asMain
	
Sub asMain()
Dim xTableNm

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("WK_ComCD")					'企業CD
	apStrShokuzaiCd = Request("txtShokuzaicd")			'食材CD
	apStrShokuzaiNm = Request("txtShokuzaiNm")			'食材略称
	apStrShokuZaiKana = Request("txtShokuzaiKana")		'食材ｶﾅ名称
	apLngDaiBunruiCd = Request("selDaiBunrui")			'大分類CD
	apLngChuBunruiCd = Request("selChuBunrui")			'中分類CD
	apLngChoriCd = Request("selChoriCd")				'調理単位
	apLngStandardPrice = Request("txtStandardPrice")	'標準単価

	If apLngDaiBunruiCd = "NOSELECT" Then  apLngDaiBunruiCd = 0000	
	If apLngChuBunruiCd = "NOSELECT" Then  apLngChuBunruiCd = 0000
	If apLngChoriCd = "NOSELECT" Then  apLngChoriCd = 0000
	
	Select case Request("hidPhase")
	case 7
	'削除		
		'データチェック
		if not afDeleteChk(xTableNm) then
			%>
			<body>
				<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center>
						<font color="red"><strong>食材コード「<% = apStrShokuzaiCd  %>」は、<br>
					<%= xTableNm%>に登録されています。</strong></font>	</center></td></tr>
				</table>
				</body>
			</html>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		End If 
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
		
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
					<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
function afDeleteChk(xTableNm)
'************************************************************************
'*  関数名　　: Sub afDeleteChk() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: True, False
'*  備考　　　:
'*  更新履歴　: 2006/06/29 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************


	'データベース接続
	call cfConnectDatabase
	
	afDeleteChk = false

	'データ削除チェック	
	xStr = " SELECT * FROM M_基本食材選択" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"
	
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				xTableNm = "M_基本食材選択"
				 Exit Function
			Else
				objRS.Close
			End If
				

	xStr = " SELECT * FROM M_店舗ﾚｼﾋﾟ" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"
	
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				xTableNm = "M_店舗ﾚｼﾋﾟ"
				 Exit Function
			Else
				objRS.Close
			End If
	
	xStr = " SELECT * FROM M_ﾚｼﾋﾟ" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"
	
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				xTableNm = "M_ﾚｼﾋﾟ"
				 Exit Function
			Else
				objRS.Close
			End If
	
	'データベース接続解除
	call cfCloseDatabase
	
	afDeleteChk = true	
end function
%>


<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	'名称取得
	xStr = " SELECT 大分類名称 FROM M_大分類" & _
		   " WHERE 企業CD= " & aglngKigyoCd & _
		   " AND 大分類CD = " & apLngDaiBunruiCd 
	apStrDaiBunruiNm = afGetValueNm(xStr)
	

	xStr = " SELECT 中分類名称 FROM M_中分類" & _
	   " WHERE 企業CD= " & aglngKigyoCd & _
	   " AND 大分類CD = " & apLngDaiBunruiCd & _
	   " AND 中分類CD = " & apLngChuBunruiCd

	apStrChuBunruiNm = afGetValueNm(xStr)


	xStr = " SELECT 単位名称 FROM M_単位" & _
	   " WHERE 単位CD= " & apLngChoriCd
	   
	apStrChoriTaniNm = afGetValueNm(xStr)

	'HTML作成
	%>
	<table WIDTH="360px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

	<tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材コード</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrShokuzaiCd  %></label>
			<input type="hidden" name="txtShokuzaicd" value="<% = apStrShokuzaiCd  %>"></td></tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材略称</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrShokuzaiNm  %></label>
			<input type="hidden" name="txtShokuzaiNm" value="<% = apStrShokuzaiNm  %>"></td></tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材カナ名称</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrShokuZaiKana  %></label>
			<input type="hidden" name="txtShokuzaiKana" value="<% = apStrShokuZaiKana  %>"></td></tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrDaiBunruiNm  %></label>
			<input type="hidden" name="selDaiBunrui" value="<% = apLngDaiBunruiCd  %>"></td></tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrChuBunruiNm  %></label>
			<input type="hidden" name="selChuBunrui" value="<% = apLngChuBunruiCd  %>"></td></tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調理単位</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrChoriTaniNm  %></label>
			<input type="hidden" name="selChoriCd" value="<% = apLngChoriCd  %>"></td></tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準単価</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apLngStandardPrice  %></label>
			<input type="hidden" name="txtStandardPrice" value="<% = apLngStandardPrice  %>"></td></tr>

	</table>
	<p>
	<table align="center" border="0" cellPadding="1" cellSpacing="1" width="340px">
	<tr>
		<td align="center">
			<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table></form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT 基本食材CD FROM M_基本食材" & _
		  " WHERE 企業CD = " & aglngKigyoCd & _		
		  " AND 基本食材CD = '" & apStrShokuzaiCd & "'"

	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red"><strong>食材コード「<% = apStrShokuzaiCd %>」はすでに登録済みです</strong></font>
			<p>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="txtShokuzaicd" value="<% = apStrShokuzaiCd %>">
				<input type="hidden" name="txtShokuzaiNm" value="<% = apStrShokuzaiNm %>">
				<input type="hidden" name="txtShokuzaiKana" value="<% = apStrShokuZaiKana %>">
				<input type="hidden" name="selDaiBunrui" value="<% = apLngDaiBunruiCd %>">
				<input type="hidden" name="selChuBunrui" value="<% = apLngChuBunruiCd %>">
				<input type="hidden" name="selChoriCd" value="<% = apLngChoriCd %>">
				<input type="hidden" name="txtStandardPrice" value="<% = apLngStandardPrice %>">
				
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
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
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = "SELECT 基本食材CD FROM M_基本食材" & _
		   " WHERE 基本食材CD = '" & apStrShokuzaiCd & "'"
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>食材コード「<% = apStrShokuzaiCd  %>」は、<br>
					既にデータが削除されています</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	Call cfCloseDatabase
end function
%>

<%
'選択されたコードの名称を取得(コンボ用)
function afGetValueNm(xStr)
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if

	objRS.Open xStr, objConn
	If Not(objRS.EOF) Then
		afGetValueNm = objRS(0)
	Else
		afGetValueNm = "選択なし"
	End If
	objRS.Close

	'データベース接続解除
	Call cfCloseDatabase
	
End Function
%>
