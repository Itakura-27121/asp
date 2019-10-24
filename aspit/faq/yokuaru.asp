<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ログイン履歴検索結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　    : 2009/09/08 新規作成  by 清家
'*  更新履歴　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
<body>
<%
Dim xIdx
Dim xSQL
Dim xID
Dim xTemp
Dim xTmpAry()
Dim Userflg

call asMain

Sub asMain()
	'データベース接続
	if not cfConnectDatabase then 
		Call csOutputLogTxt(Err.Number, "(Yokuaru.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
		Call cfCloseDatabase
		Exit Sub
	end if
	'管理者かどうかで場合分け
	'権限チェック
	xSQL =			" select	ユーザID	from M_ユーザ"
	xSQL = xSQL &	" Where		企業CD = "	 & (Session("ComCD"))
	xSQL = xSQL &	" and		ユーザID = '" & Session("LogonID") & "'"
	xSQL = xSQL &	" and		利用者区分 = "	& 1
	Select Case cfMkArraySearchData(xSQL, xTemp, xTmpAry, False)
		'☆エラー
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "(Yokuaru.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Call cfCloseDatabase
		    Exit Sub
		'☆取得成功(管理者)
		Case SQL_SUCCESS
			Userflg = 1
		'☆取得データなし(ユーザ)
		Case SQL_DATA_NONE
			Userflg = 0
	End Select
'10/22修正前
'	xSQL = " SELECT distinct kn_問合せ.問合ID,件名,内容,回答内容,業務名称,KN_回答.ファイル名 ,KN_業務一覧.業務CD FROM KN_問合せ"
'	xSQL = xSQL & " left join KN_回答 on kn_問合せ.問合ID=kn_回答.問合ID"
'	xSQL = xSQL & " left join KN_問合業務ﾘﾝｸ on kn_問合せ.問合ID=KN_問合業務ﾘﾝｸ.問合ID"
'	xSQL = xSQL & " left join KN_業務一覧 on KN_問合業務ﾘﾝｸ.業務CD=KN_業務一覧.業務CD"
'	if userflg=0 then
	'修正後
'		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
'		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
'		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
'		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
'	end if
'	xSQL = xSQL & " WHERE よくある質問ﾌﾗｸﾞ = 1"
'	xSQL = xSQL & " and 回答内容 <> ''"
'	if userflg=0 then
'		xSQL = xSQL & " and ユーザ表示区分 = 1"
'	end if
'	xSQL = xSQL & " order by KN_業務一覧.業務CD , kn_問合せ.問合ID"
'10/22修正後
	xSQL = " SELECT distinct kn_問合せ.問合ID,件名,内容,回答内容,KN_回答.ファイル名 , "
	xSQL = xSQL & " case when kn_問合せ.更新日付 > kn_回答.更新日付 then kn_問合せ.更新日付 else kn_回答.更新日付 end as 更新日付 "
	xSQL = xSQL & " FROM KN_問合せ"
	xSQL = xSQL & " left join KN_回答 on kn_問合せ.問合ID=kn_回答.問合ID"
	xSQL = xSQL & " left join KN_問合業務ﾘﾝｸ on kn_問合せ.問合ID=KN_問合業務ﾘﾝｸ.問合ID"
	xSQL = xSQL & " left join KN_業務一覧 on KN_問合業務ﾘﾝｸ.業務CD=KN_業務一覧.業務CD"
	if userflg=0 then
	'修正後
		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
	end if
	xSQL = xSQL & " WHERE よくある質問ﾌﾗｸﾞ = 1"
	xSQL = xSQL & " and 回答内容 <> ''"
	if userflg=0 then
		xSQL = xSQL & " and ユーザ表示区分 = 1"
	end if
	xSQL = xSQL & " order by 更新日付 desc"
	select case cfMkArraySearchData(xSQL,xTemp,xTmpAry,false)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			call asDisplayMsg(1)
			Call cfCloseDatabase
			Exit Sub
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "(Yokuaru.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			call asDisplayMsg(99)
			Call cfCloseDatabase
			Exit Sub
	end select
%>
<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
<!--iPad,iPhoneﾛｸﾞｵﾝ時以外は、ｽｸﾛｰﾙさせる-->
<div style="width:750;height:100%;overflow-y:auto;">
<%End If%>
	<table width="650" border="0">
		<%
		xIdx=0
		DO until xIdx=xTemp%>
				<!--業務には関係なく出力する。業務名で分けない。
				<%if xIdx=0 then%>
					<tr height="30px">
						<td WIDTH="200">
							&nbsp;
						</td>
						<td WIDTH="450" valign="bottom" align="center" colspan="2">
							<table border="0" WIDTH="450">
								<tr>
									<td WIDTH="30%">											
										<div style="border: 1px solid black;background-color:#98fb98;">
											&nbsp;■&nbsp;<%=xTmpAry(4,xIdx)%>
										</div>
									</td>
									<td WIDTH="30%">&nbsp;</td>
									<td WIDTH="40%">&nbsp;</td>
								</tr>
							</table>
						</td>
					</tr>
				<%elseif xTmpAry(4,xIdx)<>xTmpAry(4,xIdx-1) then%>
					<tr height="30px">
						<td WIDTH="200">
							&nbsp;
						</td>
						<td WIDTH="450" valign="bottom" align="center" colspan="2">
							<table border="0" WIDTH="450">
								<tr>
									<td WIDTH="30%">											
										<div style="border: 1px solid black;background-color:#98fb98;">
											&nbsp;■&nbsp;<%=xTmpAry(4,xIdx)%>
										</div>
									</td>
									<td WIDTH="30%">&nbsp;</td>
									<td WIDTH="40%">&nbsp;</td>
								</tr>
							</table>
						</td>
					</tr>
				<%end if%>
				-->
				<tr height="15px">
					<td WIDTH="200">
						&nbsp;
					</td>
					<td WIDTH="27" align="center" valign="top">
						<img Src="../Image/midashi/NewQ.gif" WIDTH="27" HEIGHT="27">
					</td>
					<td nowrap style="word-break:break-all;" WIDTH="360px">
						<%=xTmpAry(2,xIdx)%>
					</td>
				</tr>
				<tr height="15px">
					<td colspan="3">
						&nbsp;
					</td>
				</tr>
				<tr>
					<td WIDTH="200">
						&nbsp;
					</td>
					<td WIDTH="27" align="center" valign="top">
						<img Src="../Image/midashi/NewA.gif" WIDTH="27" HEIGHT="27">
					</td>
					<td nowrap style="word-break:break-all;" WIDTH="360px">
						<%=xTmpAry(3,xIdx)%>
					</td>
				</tr>
				<tr height="15px">
					<td colspan="3">
						&nbsp;
					</td>
				</tr>
				<%if isnull(xTmpAry(4,xIdx))=false then%>
				<tr height="15px">
					<td WIDTH="200">
						&nbsp;
					</td>
					<td WIDTH="27" align="center" valign="top">
						<img Src="../Image/midashi/NewF.gif" WIDTH="27" HEIGHT="27">
					</td>
					<td>
						<iframe name="ifraFile" height="15" src="filedownload.asp?hidID=<%=xTmpAry(0,xIdx)%>" scrolling="no" frameborder="0" marginheight="0" marginwidth="0" framespacing="0">
						</iframe>
					</td>
				</tr>
				<tr height="15px">
					<td colspan="3">
						&nbsp;
					</td>
				</tr>
				<%end if%>
				<tr height="30px">
					<td colspan="3">
						&nbsp;
					</td>
				</tr>
		<%
			xIdx=xIdx+1
		Loop%>
	</table>
<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
</div>
<%End If%>
</body>
</html>
<%end sub%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by Seike
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "よくある質問はありません。"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="650" align="left">
		<tr align="center">
			<td NOWRAP align="center">
				<font color="red">
					<strong><%=xMsg%></strong>
				</font>
			</td>
		</tr>
	</table>
</body>
	
</html>
	<% 

End sub
%>