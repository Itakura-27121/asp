<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/02 Ver 001 版数を001とする  by 田中
'*　　　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'*          　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
%>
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

//add sta Rev 10.12.1
//ﾎﾞﾀﾝ押下後のdisabled制御
function asBtnDisable(jMode){
    if (jMode==0){
        //更新・戻るﾎﾞﾀﾝdisable
        document.frmKoushin.button1.disabled = true;
        document.frmKoushin.button2.disabled = true;
	}else{
		document.form1.reset1.disabled = true;
	}
}
//add end Rev 10.12.1

//-->
</script>
<%
	Dim agstrButtonname		    'フォームボタン名(value)
    Dim apstrMessage            'メッセージ
    Dim apblnExeButtonExistFlg  '[登録・削除・更新]ボタン存在フラグ(True:存在する,False:存在しない)
    apblnExeButtonExistFlg = True

    Const P_CON_MSG_UPDATE = "以下の内容で更新しますか？"
    Const P_CON_MSG_MISHIME_HACCHU_DATA_EXIST = "該当の店舗・部門にて設定した終了日付より<br>後に納品する未締の発注データが存在します。<br>発注を取り消すか、終了日付を納品日より後に設定し変更を行ってください。"

	'メイン
	call asMain
	
Sub asMain()
    Dim xEndDate    '終了日

	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red size=4>以下の内容を削除しますか？</FONT></CENTER>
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
				<P><CENTER><FONT color=red size=4>以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
        'DB接続
        If cfConnectDatabase Then
		    'データチェック
		    if not afKoushinChk then exit sub
            xEndDate = Right("0000" & Request("txtYear"),4) & "/" & Request("selMonth") & "/" & Request("selDay")
            If xEndDate = "0000/00/00" Then
                apstrMessage = P_CON_MSG_UPDATE
            Else
                '未締め発注データチェック
                If Not afCheckMishimeHacchuData(xEndDate) Then
                    'DB接続解除
                    Call cfCloseDatabase
                    Exit Sub
                End If
            End If
            'DB接続解除
            Call cfCloseDatabase
        Else
            'DB接続エラー
            Call asDisplayMsg(99)
            Exit Sub
        End If
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red size=4><%=apstrMessage%></FONT></CENTER>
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
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim xDataHiduke	'hidden項目用終了日付
Dim xDispHiduke	'表示用終了日付
Dim xstrInputType

    If apblnExeButtonExistFlg Then
        xstrInputType = "button"
    Else
        xstrInputType = "hidden"
    End If

	'HTML作成
	%>
	<table WIDTH="385px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>店舗コード</font></td>
		<td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidTenpoCd") %></label>  
			<input type="hidden" name=hidTenpoCd value="<% = Request("hidTenpoCd") %>"></td></tr>
	<tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>店舗名称</font></td>    
	    <td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidTenpoNm") %></label>  
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
	<tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>部門コード</font></td>
	    <td nowrap width="305px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidBumonCd") %></label>
			<input type="hidden" name=hidBumonCd value="<% = Request("hidBumonCd") %>"></td></tr>
	<tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>部門名称</font></td>
	    <td nowrap width="305px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidBumonNm") %></label>
			<input type="hidden" name=hidBumonNm value="<% = Request("hidBumonNm") %>"></td></tr>    	    		       
	<tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>部門ｶﾅ名称</font></td>
	    <td nowrap width="305px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidBumonKana") %></label>
			<input type="hidden" name=hidBumonKana value="<% = Request("hidBumonKana") %>"></td></tr>
	<!-- add sta Rev 10.12.1 -->
	<tr>
		<td bgcolor="<%=MASTER_TABLE_TITLE%>"><font color=white>終了日付</font></td>
		<%If Request("txtYear") <> "" Then
			xDataHiduke = Right("0000" & Request("txtYear"),4) & "/" & Request("selMonth") & "/" & Request("selDay")
			xDispHiduke = Right("0000" & Request("txtYear"),4) & "年&nbsp;" & Request("selMonth") & "月&nbsp;" & Request("selDay") & "日"
		Else
			xDataHiduke = ""
			xDispHiduke = ""
		End If%>
		<td nowrap width="305px" height="27px" bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<label><%=xDispHiduke%></label>
			<input type="hidden" name=hidHiduke value="<%=xDataHiduke%>">
		</td>
	</tr>
	<!-- add end Rev 10.12.1 -->
	</TABLE>
	<!-- add sta Rev 10.12.1 -->
	<table align="center" border="0" cellPadding="0" cellSpacing="0" width="340px">
	<tr>
		<td nowrap>
			<font color="red">※終了日付以降、発注条件設定には表示されません。</font>
		</td>
	</tr>
	</table>
	<!-- add end Rev 10.12.1 -->
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="<%cwStr(xstrInputType)%>" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			    onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;asBtnDisable(0);frmKoushin.submit();" id=button1 name=button1></TD>
		<TD align=center>
			<INPUT type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2 onclick="asBtnDisable(0);frmKoushin.submit();">
		</TD>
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'************************************************************************
Dim xDataHiduke

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 店舗CD,部門CD from M_部門"
	xStr = xStr & " where 店舗CD = " & Request("hidTenpoCd") & " and 部門CD = " & Request("hidBumonCd") & " and 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red size=4><STRONG>部門コード「<% = Request("hidBumonCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
				<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
				<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>">
				<input type="hidden" name="hidBumonKana" value="<% = Request("hidBumonKana") %>">
			<!-- add sta Rev 10.12.1 -->
				<%If Request("txtYear") <> "" Then
					xDataHiduke = Right("0000" & Request("txtYear"),4) & "/" & Request("selMonth") & "/" & Request("selDay")
				Else
					xDataHiduke = ""
				End If%>
				<input type="hidden" name="hidHiduke" value="<%=xDataHiduke%>">
			<!-- add end Rev 10.12.1 -->
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1 onclick="asBtnDisable(1);form1.submit();">
			</FORM></CENTER></TD></TR>
			</TABLE>
		</BODY>
		</HTML>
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************

	afKoushinChk = true
	
	'データ削除チェック
	xStr ="Select 店舗CD,部門CD from M_部門"
	xStr = xStr & " where 店舗CD = " & Request("hidTenpoCd") & " and 部門CD = " & Request("hidBumonCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red size=4><STRONG>部門コード「<% = Request("hidBumonCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
	end if
	objRS.Close
end function
%>

<%
Function afCheckMishimeHacchuData(ByVal vEndDate)
'************************************************************************
'*  関数名      : Function afCheckMishimeHacchuData
'*  機能概要    : 未締め発注データチェック
'*  引数        : ByVal vEndDate : 終了日(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 終了日よりも納品日が後の未締め発注データが存在するかチェック
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp

    afCheckMishimeHacchuData = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 企業CD "
    xSql = xSql & " FROM H_発注F "
    xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
    xSql = xSql & " AND 店舗CD = " & Request("hidTenpoCd")
    xSql = xSql & " AND 部門CD = " & Request("hidBumonCd")
    xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0 "
    xSql = xSql & " AND 発注数量 > 0 "
    xSql = xSql & " AND 納品日 > '" & vEndDate & "'"

    xResultCode = cfGetSearchData(xSql,xTemp,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrMessage = P_CON_MSG_MISHIME_HACCHU_DATA_EXIST
        apblnExeButtonExistFlg = False
        afCheckMishimeHacchuData = True
    Case SQL_DATA_NONE
        apstrMessage = P_CON_MSG_UPDATE
        afCheckMishimeHacchuData = True
    Case Else
        'SQL_NG
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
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
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

