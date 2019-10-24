<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="../common/putlog.asp"-->
<%
'************************************************************************
'*　ファイル名　　: menu.asp
'*　版数　　　　　: 001
'*　機能概要　　　: コマンド画面を表示
'*　備考　　　　　:
'*　更新履歴　　　: 2011/02/04 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%Select Case Session("LogonDevice")%>
<%Case G_CON_IPAD, G_CON_IPHONE%>
<meta name="viewport" content="width=1010px">
<%End Select%>
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
Const P_CON_TITLE_INTERVAL	= "60px"	'ﾀｲﾄﾙの間隔
Const P_CON_TITLE_HEIGHT	= "50px"	'ﾀｲﾄﾙ幅
Const P_CON_BUTTON_INTERVAL	= "65px"	'ﾎﾞﾀﾝの間隔
Const P_CON_BUTTON_COUNT_ROW= 2			'横に並べるﾎﾞﾀﾝの個数

Const P_CON_MENUID			= 0	'ﾒﾆｭｰID
Const P_CON_MENUNAME		= 1	'ﾒﾆｭｰ名
Const P_CON_SUBMENUID		= 2	'ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID
Const P_CON_SUBMENUNAME		= 3	'ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称
Const P_CON_ORDER			= 4	'表示順位
Const P_CON_TITLE			= 5	'ﾀｲﾄﾙ
Const P_CON_LINKURL			= 6	'LinkURL
Const P_CON_COMMENT			= 7	'ｺﾒﾝﾄ
Const P_CON_GPID			= 8	'GPID
Const P_CON_FLG				= 9	'改行ﾌﾗｸﾞ
Dim apstrMenu()

	Call Main
%>

<%
Sub Main()

	'ﾃﾞｰﾀ取得
	If afGetMenuTitle() = False Then
		Exit Sub
	End If

	'画面表示
	Call asEditHTML()

End Sub
%>

<% 
Function afGetMenuTitle()
'************************************************************************
'*　関数名　　: afGetMenuTitle() 
'*　版数　　　: 001
'*　機能概要　: ﾒﾆｭｰ定義ﾃﾞｰﾀの取得
'*　引数　　　: なし
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx		'ｶｳﾝﾀ
Dim xCnt		'ｶｳﾝﾄ
Dim xMenuId		'控ﾒﾆｭｰID
Dim xSabuId		'控ｻﾌﾞﾒﾆｭｰID

	afGetMenuTitle = False		'戻値初期化

	xSql = "SELECT M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & ",M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & ",ISNULL(M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称,'') AS ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.表示順位"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.LinkURL"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ｺﾒﾝﾄ"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.GPID"
	xSql = xSql & ",0 AS 改行ﾌﾗｸﾞ"
	'FROM
	xSql = xSql & " FROM M_ﾒﾆｭｰ定義"
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_未使用PGﾒﾆｭｰ" 
	xSql = xSql & "            WHERE 企業CD=" & Session("ComCd") 
	xSql = xSql & "            AND ﾕｰｻﾞID='" & Session("LogonID") & "') WK_未使用ﾒﾆｭｰ"
	xSql = xSql & " ON M_ﾒﾆｭｰ定義.GPID=WK_未使用ﾒﾆｭｰ.GPID" 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID" 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID" 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.LinkURL=WK_未使用ﾒﾆｭｰ.LinkURL"
	'JOIN
	xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ" 
	xSql = xSql & " ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
	'JOIN
	xSql = xSql & " LEFT JOIN M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ"
	xSql = xSql & " ON M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID = M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID"
	'WHERE
	xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
	xSql = xSql & " AND WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID Is Null "
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID IN (SELECT ﾒﾆｭｰ番号 FROM M_ユーザ" 
	xSql = xSql & "				INNER JOIN M_ﾒﾆｭｰ管理" 
	xSql = xSql & "				ON M_ユーザ.企業CD=M_ﾒﾆｭｰ管理.企業CD" 
	xSql = xSql & "				AND M_ユーザ.ﾕｰｻﾞID=M_ﾒﾆｭｰ管理.ﾕｰｻﾞID" 
	xSql = xSql & "            WHERE M_ユーザ.企業CD=" & Session("WK_ComCd") 
	xSql = xSql & "            AND M_ユーザ.店舗CD=" & Session("WK_BrcCd") & ")"
	xSql = xSql & " AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
	xSql = xSql & " AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.携帯ﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID <> 0"
	xSql = xSql & " ORDER BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位"

	xResult = cfMkArraySearchData(xSql,xTemp,apstrMenu,true)
	
	Select Case xResult 
	Case SQL_DATA_NONE
		Call asDisplayMsg(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
		Call asDisplayMsg(SQL_NG)
		Call csOutputLogTxt(err.number, "afGetMenuTitle(menu.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		Exit Function
	End Select
	
	'**改行ﾌﾗｸﾞを立てる処理**********************
	xMenuId = 0
	xSabuId = 0
	For xIdx = 0 To Ubound(apstrMenu,2)
		'ﾒﾆｭｰID or ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰIDがちがってたら、一つ前の改行ﾌﾗｸﾞを立て、ｶｳﾝﾄﾘｾｯﾄ
		If Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Or Cint(apstrMenu(P_CON_SUBMENUID,xIdx)) <> xSabuId Then
			If xIdx <> 0 Then
				apstrMenu(P_CON_FLG,xIdx-1) = 1
			End If
			xCnt = 0
		End If
		'ﾎﾞﾀﾝｶｳﾝﾄ
		If xCnt < P_CON_BUTTON_COUNT_ROW Then
			xCnt = xCnt + 1
		End If
		'ﾎﾞﾀﾝｶｳﾝﾄが最大値のとき、改行ﾌﾗｸﾞを立てる
		If xCnt = P_CON_BUTTON_COUNT_ROW Then
			apstrMenu(P_CON_FLG,xIdx) = 1
			xCnt = 0
		End If
		xMenuId = Cint(apstrMenu(P_CON_MENUID,xIdx))
		xSabuId = Cint(apstrMenu(P_CON_SUBMENUID,xIdx))
	Next
	
	afGetMenuTitle = True		'戻値設定
	
End Function
%>

<% 
Sub asEditHTML()
'************************************************************************
'*　関数名　　: asEditHTML() 
'*　版数　　　: 001
'*　機能概要　: 画面表示
'*　引数　　　: なし
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田 
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xMenuId		'控ﾒﾆｭｰID
Dim xSabuId		'控ｻﾌﾞﾒﾆｭｰID
Dim xCnt		'ﾀｲﾄﾙｶｳﾝﾀ
Dim xColSpan	'ﾎﾞﾀﾝのRowSpan

xMenuId = 0
xSabuId = 0
xCnt	= 0
%>
<body>
<table width="1000px" cellspacing="0" cellpadding="0" border="0" align="center" style="min-height:590px;">
<%'◆Topに戻るﾎﾞﾀﾝ◆◆◆◆◆◆◆◆◆◆◆◆%>
<tr height="80px">
	<td align="center" valign="middile">
	<table width="90%" height="100%" align="center">
		<tr><td align="right">
			<img src="images/top.gif" alt="Topに戻る" name="btnTop" style="cursor: pointer" onclick="frmTop.submit();" WIDTH="140" HEIGHT="70">
		</td></tr>
	</table>
	<form action="<%=Application("Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</td>
</tr>
<%'◆ﾎﾞﾀﾝ処理◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
<tr>
	<td align="left">
	<table width="100%" height="100%" align="left">
	<%'▼ﾙｰﾌﾟ開始%>
	<%For xIdx = 0 To Ubound(apstrMenu,2)%>
		<%'ﾒﾆｭｰIDが違ってたら%>
		<%If Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Then%>
		<tr height="<%=P_CON_TITLE_INTERVAL%>">
			<td align="center" valign="middle">
				<table width="90%" height="<%=P_CON_TITLE_HEIGHT%>" bgcolor="orange">
					<tr><td align="left" style="font-size:18pt;"><b>&nbsp;&nbsp;<%=apstrMenu(P_CON_MENUNAME,xIdx)%></b>
					</td></tr>
				</table>
			</td>
		</tr>
		<%xCnt = 0%>
		<%End If%>		
		<%'ﾒﾆｭｰID or ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰIDがちがってたら%>
		<%If Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Or Cint(apstrMenu(P_CON_SUBMENUID,xIdx)) <> xSabuId Then%>
		<tr height="<%=P_CON_TITLE_INTERVAL%>">
			<td align="center" valign="middle">
				<table width="90%" height="<%=P_CON_TITLE_HEIGHT%>">
					<tr>
						<td align="left" width="20px">
							<img src="../../image/mark/indexred.gif" width="10" height="30">
						</td>
						<td align="left" style="font-size:18pt;"><b>&nbsp;&nbsp;<%=apstrMenu(P_CON_SUBMENUNAME,xIdx)%></b>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<%xCnt = 0%>
		<%End If%>
		<%'ﾎﾞﾀﾝを表示%>		
		<%If xCnt = 0 Then%>
		<tr height="<%=P_CON_BUTTON_INTERVAL%>">
			<td align="center" valign="middle">
				<table width="90%" height="100%" align="center">
				<tr>
		<%End If%>
			<%If xCnt < P_CON_BUTTON_COUNT_ROW Then
				xCnt = xCnt + 1%>
					<td align="left" width="33%">
						<input type="button" name="btnMenu" value="<%=apstrMenu(P_CON_TITLE,xIdx)%>" style="width:300px;height:80px;font-size:18pt;text-align:center;" onclick="top.location.href='<%=apstrMenu(P_CON_LINKURL,xIdx)%>'">
					</td>
			<%End If%>
		<%'改行ﾌﾗｸﾞが立っている or 最後の行の時
		If Cint(apstrMenu(P_CON_FLG,xIdx)) = 1 Or xIdx = Ubound(apstrMenu,2) Then
				  Do Until xCnt = P_CON_BUTTON_COUNT_ROW%>
					<td align="left" width="33%">&nbsp;</td>
				<%xCnt = xCnt + 1
				  Loop%>
				</tr>
				</table>
			</td>
		</tr>
		<%xCnt = 0
		  End If%>
		<%xMenuId = Cint(apstrMenu(P_CON_MENUID,xIdx))
		  xSabuId = Cint(apstrMenu(P_CON_SUBMENUID,xIdx))%>
	<%Next%>
	<%'▲ﾙｰﾌﾟ終了%>
	</table>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asDisplayMsg(vMsgCd)
'************************************************************************
'*　関数名　　: asDisplayMsg() 
'*　版数　　　: 001
'*　機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*　引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xMsg	'ﾒｯｾｰｼﾞ

	Select Case vMsgCd
		Case SQL_DATA_NONE
			xMsg = "ご利用の端末で表示できるメニューがありません(管理者に問い合わせてください)"
		Case SQL_NG
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select	
%>
<body bgcolor="Gainsboro">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<%'◆Topに戻るﾎﾞﾀﾝ◆◆◆◆◆◆◆◆◆◆◆◆%>
	<tr height="80px">
		<td align="right" valign="middile">
		<table width="100%" height="100%" align="right">
			<tr><td align="right">
				<img src="images/TopBack.gif" alt="Topに戻る" name="btnTop" style="cursor: pointer" onclick="frmTop.submit();" WIDTH="200" HEIGHT="40">
			</td></tr>
		</table>
		<form action="<%=Application("Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
		</form>
		</td>
	</tr>
	<%'◆表示するﾒｯｾｰｼﾞ◆◆◆◆◆◆◆◆◆◆◆◆%>
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red" style="font-size:18pt;"><strong><%=xMsg%></strong></font>
			</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
End sub
%>