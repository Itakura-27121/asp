<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 配送ルートグループマスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/09 Ver 001 版数を001とする  by Suzuki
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
	'営業所存在チェック・営業所名取得
	If Request("hidEigyoukuNo") = 0 Then
		Txtkigyoumei = "未設定"
	Else
		If Not afTourokuChkEigyo Then Exit Sub
	End If
	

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
					配送ﾙｰﾄ設定も削除されますがよろしいですか？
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
	<table WIDTH="325px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	
	<TR>
	    <TD noWrap width=110px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>営業所名</FONT></TD>
	    <TD noWrap width=280px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Txtkigyoumei %></LABEL>
			<INPUT type="hidden" name="hidEigyoukuNo" value="<% = Request("hidEigyoukuNo") %>"></TD></TR>
			<INPUT type="hidden" name="hidEigyoukuName" value="<% = Txtkigyoumei %>"></TD></TR>

	<TR>
	    <TD noWrap bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>配送ﾙｰﾄｸﾞﾙｰﾌﾟｺｰﾄﾞ</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidRouteGpCd") %></LABEL>
			<INPUT type="hidden" name="hidRouteGpCd" value="<% = Request("hidRouteGpCd") %>"></TD></TR>
	<TR>
	    <TD noWrap bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidRouteGpNm") %></LABEL>
			<INPUT type="hidden" name="hidRouteGpNm" value="<% = Request("hidRouteGpNm") %>"></TD></TR>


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
	'戻値初期値設定
	afTourokuChk = false
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr = ""
	xStr = xStr & "SELECT 仕入先CD"
	xStr = xStr & "     , 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "     , ﾕｰｻﾞID"
	xStr = xStr & "     , 更新日付"
	xStr = xStr & "  FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & " WHERE 仕入先CD = " & aglngKigyoCd 
	xStr = xStr & "   AND 営業所CD = " & Request("hidEigyoukuNo")
	xStr = xStr & "   AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & Request("hidRouteGpCd") 
	
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>配送ﾙｰﾄｸﾞﾙｰﾌﾟCD「<% = Request("hidRouteGpCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<INPUT type="hidden" name="hidPhase" value="3">
				<INPUT type="hidden" name=hidRouteGpCd value="<% = Request("hidRouteGpCd") %>">
				<INPUT type="hidden" name=hidRouteGpNm value="<% = Request("hidRouteGpNm") %>">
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
	'正常終了
	afTourokuChk = true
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	'戻値初期値設定
	afTourokuChkEigyo = false
	'データベース接続
	call cfConnectDatabase
	
	xStr = ""
	xStr = xStr & "SELECT 営業所略称"
	xStr = xStr & "  FROM M_仕入先営業所"
	xstr = xstr & " WHERE 仕入先CD=" & aglngKigyoCd
	If Request("hidEigyoukuNo") <> "0" Then
		xstr = xstr & "   AND 営業所CD=" & Request("hidEigyoukuNo")
	End If
	
	objRS.Open xStr,objConn
	if objRS.EOF then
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
	
	'データベース接続解除
	call cfCloseDatabase
	'正常終了
	afTourokuChkEigyo = true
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	'戻値初期値設定
	afKoushinChk = false
	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = ""
	xStr = xStr & "SELECT 仕入先CD"
	xStr = xStr & "     , 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "     , ﾕｰｻﾞID"
	xStr = xStr & "     , 更新日付"
	xStr = xStr & "  FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & "   AND 営業所CD=" & Request("hidEigyoukuNo")
	xStr = xStr & "   AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & Request("hidRouteGpCd") 
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red><STRONG>配送ﾙｰﾄｸﾞﾙｰﾌﾟCD「<% = Request("hidRouteGpCd") %>」は、ユーザにより<BR>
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
			<INPUT type="hidden" name="hidRouteGpCd" value="<% = Request("hidRouteGpCd") %>">
			<INPUT type="hidden" name="hidRouteGpNm" value="<% = Request("hidRouteGpNm") %>">
	<%
	
	'データベース接続解除
	call cfCloseDatabase
	'正常終了
	afKoushinChk = true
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by Suzuki
'************************************************************************
Dim apstrKubun

	afSakujoChk = false

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = ""
	xStr = xStr & "SELECT 仕入先CD"
	xStr = xStr & "     , 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "  FROM M_配送ﾙｰﾄ設定"
	xStr = xStr & " WHERE 仕入先CD = " & aglngKigyoCd 
	xStr = xStr & "   AND 営業所CD = " & Request("hidEigyoukuNo")
	xStr = xStr & "   AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & Request("hidRouteGpCd")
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

