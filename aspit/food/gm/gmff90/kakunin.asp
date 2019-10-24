<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 小口現金科目マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	Dim	aglngKigyoCd		'企業CD
	dim Txtkigyoumei        '営業所名保持
	dim apUserIdCnt
	dim apstrKinouTbl()
	dim agstrResultFlg

	 
	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	if not afTourokuChkEigyo then exit sub


	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				
				<P><CENTER>
				<FONT color=red b>
				<%if afSakujoChk = true then%>
					以下の内容を削除しますか？
				<%else%>
					仕分ｸﾞﾙｰﾌﾟ設定も削除されますがよろしいですか？
				<%end if%>
				</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red b>以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red b>以下の内容で更新しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録確認のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrTemp
					
	'HTML作成
	%>
	<table WIDTH="400px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	
	<TR>
	    <TD width=90px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>営業所名</FONT></TD>
	    <TD noWrap height=26px bgcolor=<% = MASTER_TABLE_FIELD %>><LABEL><% = Txtkigyoumei %></LABEL>
			<INPUT type="hidden" name="hidEigyoukuNo" value="<% = Request("hidEigyoukuNo") %>"></TD></TR>
			<INPUT type="hidden" name="hidEigyoukuName" value="<% = Txtkigyoumei %>"></TD></TR>

	<TR>
	    <TD width=90px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ</FONT></TD>
	    <TD noWrap height=26px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidKamokuCd") %></LABEL>
			<INPUT type="hidden" name="hidKamokuCd" value="<% = Request("hidKamokuCd") %>"></TD></TR>
	<TR>
	    <TD width=90px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>仕分ｸﾞﾙｰﾌﾟ名称</FONT></TD>
	    <TD noWrap width=280px height=26px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidKamokuNm") %></LABEL>
			<INPUT type="hidden" name="hidKamokuNm" value="<% = Request("hidKamokuNm") %>"></TD></TR>


	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
		<TD align=center>
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
	</TABLE></FORM></TD></TR>
	</TABLE>
	</BODY>
	</HTML>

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
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrKubun

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	
	xStr =" SELECT 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ "
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & Request("hidEigyoukuNo")
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & Request("hidKamokuCd") 
	
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ「<% = Request("hidKamokuCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<INPUT type="hidden" name="hidPhase" value="3">
				<INPUT type="hidden" name=hidKamokuCd value="<% = Request("hidKamokuCd") %>">
				<INPUT type="hidden" name=hidKamokuNm value="<% = Request("hidKamokuNm") %>">
				<input type="hidden" name="hidSyukeiKubun" value="<% = Request("hidSyukeiKubun") %>">
				<input type="hidden" name="hidSyukeiKamoku" value="<% = Request("hidSyukeiKamoku") %>">
				<input type="hidden" name="hidKeihiKubun" value="<% = Request("hidKeihiKubun") %>">
				<input type="hidden" name="hidYosanKubun" value="<% = Request("hidYosanKubun") %>">
				<input type="hidden" name="hidRiritsu" value="<% = Request("hidRiritsu") %>">
				<input type="hidden" name="hidKanrihiKbn" value="<% = Request("hidKanrihiKbn") %>">
				<input type="hidden" name="hidJinkenhiKbn" value="<% = Request("hidJinkenhiKbn") %>">
				<input type="hidden" name="hidGyoNo" value="<% = Request("hidGyoNo") %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
			</TABLE>
		</BODY>
		</HTML>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	objRS.Close
	

	
	'データベース接続解除
	call cfCloseDatabase
end function
%>
<%
function afTourokuChkEigyo()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	afTourokuChkEigyo = false
	
	if clng(Request("hidEigyoukuNo")) = 0 then  '****全営業所向け用
		Txtkigyoumei = "未設定"
		afTourokuChkEigyo = true

		exit function
	end if
	if clng(Request("hidEigyoukuNo")) = 9999 then  '****全営業所向け用
		Txtkigyoumei = "全営業所"
		afTourokuChkEigyo = true

		exit function
	end if
	
	call cfConnectDatabase
	
	xStr ="SELECT 営業所略称 FROM M_仕入先営業所 "
	xstr = xstr & " WHERE 仕入先CD=" & aglngKigyoCd
	xstr = xstr & " and 営業所CD=" & Request("hidEigyoukuNo")

	objRS.Open xStr,objConn
	if objRS.EOF then
		afTourokuChkEigyo = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red><STRONG>営業所CD「<% = Request("hidEigyoukuNo") %>」は、ユーザにより<BR>
					すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	
	Txtkigyoumei = objRS("営業所略称")
	afTourokuChkEigyo = true
	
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
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrKubun

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr =" SELECT 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ "
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & Request("hidEigyoukuNo")
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & Request("hidKamokuCd") 
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red><STRONG>仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ「<% = Request("hidKamokuCd") %>」は、ユーザにより<BR>
					すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	objRS.Close
	%>
			<INPUT type="hidden" name="hidEigyoukuNo" value="<% = Request("hidEigyoukuNo") %>">
			<INPUT type="hidden" name="hidEigyoukuName" value="<% = Txtkigyoumei %>">
			<INPUT type="hidden" name="hidKamokuCd" value="<% = Request("hidKamokuCd") %>">
			<INPUT type="hidden" name="hidKamokuNm" value="<% = Request("hidKamokuNm") %>">
	<%
	'データベース接続解除
	call cfCloseDatabase
end function
%>
<%
function afSakujoChk()
'************************************************************************
'*  関数名　　: Sub afSakujoChk() 
'*  版数　　　: 001
'*  機能概要　: 削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 対照データなし, False 削除対象設定有り
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrKubun

	afSakujoChk = false

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr =" SELECT 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD " 
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ設定 " 
	xStr = xStr & " WHERE  " 
	xStr = xStr & " 仕入先CD= " & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & Request("hidEigyoukuNo")
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & Request("hidKamokuCd")
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		afSakujoChk = true
		exit function
	end if
	objRS.Close
	'データベース接続解除
	call cfCloseDatabase
end function
%>

