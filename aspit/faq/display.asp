<%@ Language=VBScript %><% Option Explicit %>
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
'*  ファイル名　  : Toukou.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　  : 2009/09/11 Rev 9.9.11 新規作成  by 清家
'*  更新履歴　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ヘルプ詳細</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
'ﾌｨｰﾙﾄﾞ用変数

Dim apPhase								'ﾌｪｰｽﾞ
Dim apGyomTbl()							'業務テーブル
Dim apCnt								'業務件数
Dim apQATbl()							'検索結果

Dim agstrSessionID						'初期セッション用変数
Dim agStrCreateDate						'初期更新日付用変数

Const PHA_DEFAULTScreen=2				'検索結果画面
Const PHA_UPDATEScreen_TOUKOU=3			'投稿修正画面
Const PHA_DELETEProcessing_TOUKOU=5		'投稿削除処理
Const PHA_UPDATEScreen_KAITOU=6			'回答修正画面
Const PHA_DELETEProcessing_KAITOU=8		'回答消去処理

	agstrSessionID = session.SessionID	'セッションID

	agStrCreateDate = cfSetDatetime()	'システム日付

	if cfConnectDatabase = false then	'DB接続
		call asDisplayMsg(99)
	else
		'メイン処理
		call asMain
		call cfCloseDatabase	'DB接続解除
	end if
	
sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	'フェイズ設定(表示のみ)
	apPhase = cstr(Request("hidPhase"))
	'表示
	if not(asGetGyom()) then exit sub
	if not(asGetData()) then exit sub
	if (apQATbl(8,0)) <> "Null" then
		asGetWMFile()
	end if
	call asDisplayHTML()
	
End sub
%>

<%
Sub asDisplayHTML()
'************************************************************************
'*  関数名　　: asDisplayHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
Dim xRow		'ｶｳﾝﾀ
Dim xCol		'ｶｳﾝﾀ
Dim xChecked	'チェックボックス用変数
Dim xBgcolor	'バックグラウンドカラー
Dim xForecolor	'フォントカラー
%>
<body style="margin:0px;">
	<form action="Toukou.asp" method="post" name="frmMeisai" target="_self">
		<table cellspacing="0" cellpadding="0" border="0" WIDTH="750">
		<%'■ヘッダー部■%>
			<tr>
				<td>
					<img Src="../Image/header/FAQ(投稿).gif" WIDTH="776" HEIGHT="55">
				</td>
			</tr>
			<tr>
				<td>
					<table border="0" cellspacing="0" cellpadding="0" WIDTH="776">
						<tr>
							<td width="15%" align="center">
								<img src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85" style="cursor:hand" onclick="if (window.confirm('トップ画面に戻りますか？')) {frmTop.submit();}">
							</td>
							<td width="55%">
								&nbsp;
							</td>
							<td width="15%" align="right">
								&nbsp;
							</td>
							<td width="15%" align="right">
								<img src="../Image/button/modoru.gif" alt="戻る" WIDTH="85" style="cursor:hand" onclick="frmModoru.submit();">
							</td>
						</tr>
					</table>
				</td>
			</tr>
		</table>
		<%'■業務■%>
		<table border="0" CELLSPACING="0" CELLPADDING="0">
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<tr>
				<td align="left">
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/関連業務.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td nowrap style="word-break:break-all;" width="500px" align="left">
								<table border="1" WIDTH="100%" bordercolor="black" borderstyle="solid">
						<%	for xRow=0 to int((apCnt-1)/5)%>
									<tr height="22px">
						<%		for xCol=0 to 4	
									if xRow*5+xCol < apCnt then	
										if isNull(apGyomTbl(2,xRow*5+xCol)) then
											xChecked=""
											xForecolor="black"
											xBgcolor="#FFFF99"
										else
											xChecked="checked"
											xForecolor="black"
											xBgcolor="#99CCFF"
										end if	
						%>
										<td width="20%" bgcolor="<%=xBgcolor%>">
											<font color="<%=xForecolor%>"><strong><%=apGyomTbl(1,xRow*5+xCol)%></strong></font>
										</td>
									<%else%>	
										<td width="20%" bgcolor="#FFFF99">
											&nbsp;
										</td>
									<%end if%>
						<%		next	%>
									</tr>
						<%	next	%>

								</table>
							</td>
						</tr>
						<input type="hidden" name="hidCnt" value="<%=apCnt%>">
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<!--<tr align="right">
				<td>最終更新：<%'=apQATbl(5,0)%></td>
			</tr>-->
			<%'■よくある質問■%>
			<tr>
				<td align="left">
					<table CELLSPACING="1" CELLPADDING="1" border="0">
						<tr valign="top">
							<td WIDTH="133px" align="right" valign="middle">
								<img src="../Image/midashi/YokuSitu.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td nowrap style="word-break:break-all;" width="360px" align="left">
								<%if cstr(apQATbl(7,0))=1 then%>
									掲載 有
								<%else%>
									掲載 無
								<%end if%>
							</td>
						</tr>
						<input type="hidden" name="hidCnt" value="<%=apCnt%>">
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<%'■問合せ件名■%>
			<tr>
				<td align="left">
					<table border="0" CELLSPACING="1" CELLPADDING="1">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/問合せ件名.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td nowrap style="word-break:break-all;" width="360px" align="left">
								<%=apQATbl(1,0)%>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<%'■問合せ内容■%>
			<tr>
				<td align="left">
					<table border="0" CELLSPACING="1" CELLPADDING="1">
						<tr height="22px" valign="top">
							<td WIDTH="133" align="right">
								<img src="../Image/midashi/naiyou.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td nowrap style="word-break:break-all;" width="360px" align="left">
								<%=apQATbl(2,0)%>
							</td>
						</tr>
						<tr height="22px" valign="top">
							<td align="right" valign="bottom">
								&nbsp;
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td align="right" valign="bottom">
								<table border="0" align="center">
									<tr>
										<td WIDTH="85"><%'■Toukou.aspへ■%>
											<img style="cursor:hand" src="../image/button/shuusei.gif" onclick="if (window.confirm('修正を行ないますか？')){frmMeisai.hidPhase.value=<%=PHA_UPDATEScreen_TOUKOU%>;frmMeisai.submit();}" WIDTH="85" HEIGHT="27">
										</td>
		<%			if isNull(apQATbl(3,0)) then	%>
										<td WIDTH="85"><%'■削除後kekka.aspへ■%>
											<img style="cursor:hand" src="../image/button/delete.gif" onclick="if (window.confirm('削除を行ないますか？')){frmMeisai.hidPhase.value=<%=PHA_DELETEProcessing_TOUKOU%>;frmMeisai.submit();}" WIDTH="85" HEIGHT="27">
										</td>
					<%else%>
										<td WIDTH="85">
											&nbsp;
										</td>
		<%			end if	%>
									</tr>
								</table>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
	<%'■回答■%>
	<%		if not(isNull(apQATbl(6,0))) then 
				apQATbl(6,0)="最終更新：" & apQATbl(6,0)
			end if
	%>
			<!--<tr align="right">
				<td><%'=apQATbl(6,0)%></td>
			</tr>-->
			
			<tr>
				<td>
					<table border="0" CELLSPACING="1" CELLPADDING="1">
						<tr height="22px" valign="top">
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/kaitou-naiyou.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td nowrap style="word-break:break-all;" width="360px" align="left">
								<%=apQATbl(3,0)%>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr height="30px">
				<td>
					&nbsp;
				</td>
			<tr>
			<%'■添付ファイル■%>
			<tr>
				<td align="left">
					<table border="0" CELLSPACING="1" CELLPADDING="1">
						<tr height="22px" valign="top">
							<%if (apQATbl(8,0)) <> "Null" then%>
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="360px">
								<iframe name="ifraFile" height="22px" src="filedownload.asp?hidID=<%=apQATbl(0,0)%>" scrolling="no" frameborder="0" marginheight="0" marginwidth="0" framespacing="0">
								</iframe>
							</td>
							<%else%>
							<td WIDTH="133px" align="right">
								<img src="../Image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17">
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="360px">
								&nbsp;
							</td>
							<%end if%>
						</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td align="left">
					<table border="0" CELLSPACING="1" CELLPADDING="1">
						<tr height="22px" valign="top">
							<td WIDTH="133">
								&nbsp;
							</td>
							<td width="28px">
								&nbsp;
							</td>
							<td width="360px" align="right" valign="bottom">
								<table border="0" align="center">
									<tr>
			<%		if isNull(apQATbl(3,0)) then	%>

										<td WIDTH="85">
											<img style="cursor:hand" src="../image/button/kaitou.gif" onclick="if (window.confirm('回答を行ないますか？')){frmMeisai.hidPhase.value=<%=PHA_UPDATEScreen_KAITOU%>;frmMeisai.submit();}" WIDTH="85" HEIGHT="27">
										</td>
										<td WIDTH="85">
											&nbsp;
										</td>
			<%		else	%>
										<td WIDTH="85">
											<img style="cursor:hand" src="../image/button/shuusei.gif" onclick="if (window.confirm('修正を行ないますか？')){frmMeisai.hidPhase.value=<%=PHA_UPDATEScreen_KAITOU%>;frmMeisai.submit();}" WIDTH="85" HEIGHT="27">
										</td>
										<td WIDTH="85">
											<img style="cursor:hand" src="../image/button/delete.gif" onclick="if (window.confirm('削除を行ないますか？')){frmMeisai.hidPhase.value=<%=PHA_DELETEProcessing_KAITOU%>;frmMeisai.submit();}" WIDTH="85" HEIGHT="27">
										</td>
			<%		end if	%>
									</tr>
								</table>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			
			
			
		<input type="hidden" name="hidPhase" value="<%=apPhase%>">
		<input type="hidden" name="hidID" value="<%=Request("hidID")%>">
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
		
		<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
		<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
		<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidUserflg" value="<%=Request("hidUserflg")%>">
		<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
		<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
		<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
		<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
		<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
		<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
		<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
	</form>
	<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
	</form>
	<form action="kensaku_Top.asp" method="post" name="frmModoru" target="_parent">
		<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
		<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
		<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidUserflg" value="<%=Request("hidUserflg")%>">
		<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
		<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
		<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
		<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
		<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
		<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
		<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
	</form>
</body>

</html>
<% 
End sub
%>

<%
function asGetGyom()
'************************************************************************
'*  関数名　　: asGetGyom() 
'*  版数　　　: 001
'*  機能概要　: 使用業務一覧取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
Dim xSql
Dim xID

	if Request("hidID")="" then
		xID=0
	else
		xID=Request("hidID")
	end if
	xSql = " SELECT KN_業務一覧.業務CD,KN_業務一覧.業務名称,WK_業務.業務CD FROM KN_業務一覧"
	if cstr(Session("ComType"))<>CON_ASPIT then
		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
	end if
	xSql = xSql & " LEFT JOIN (SELECT * FROM KN_問合業務ﾘﾝｸ WHERE 問合ID=" & xID & ") WK_業務"
	xSql = xSql & " ON KN_業務一覧.業務CD=WK_業務.業務CD"
	xSql = xSql & " ORDER BY KN_業務一覧.業務CD"

	select case cfMkArraySearchData(xSql,apCnt,apGyomTbl,false)
	case SQL_SUCCESS
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	case else
	'エラー
	end select
	
	asGetGyom = true

end function
%>

<%
function asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 問合せ内容取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
Dim xSql
Dim xTemp
	asGetData = false
	
	xSql = " SELECT KN_問合せ.問合ID,KN_問合せ.件名,KN_問合せ.内容 "
	xSql = xSql & ",KN_回答.回答内容,KN_問合せ.ﾕｰｻﾞ表示区分 "
	xSql = xSql & ",KN_問合せ.更新日付,KN_回答.更新日付,KN_問合せ.よくある質問フラグ "
	xSql = xSql & ",KN_回答.ファイル名,KN_回答.添付ファイル "
	xSql = xSql & " FROM KN_問合せ"
	xSql = xSql & " LEFT JOIN KN_回答"
	xSql = xSql & "   ON KN_問合せ.問合ID=KN_回答.問合ID"
	xSql = xSql & " WHERE KN_問合せ.問合ID=" & Request("hidID")
	select case cfMkArraySearchData(xSql,xTemp,apQATbl,false)
	case SQL_SUCCESS
	Case SQL_DATA_NONE
		call asDisplayMsg(98)
		Exit Function
	case else
	'エラー
		call asDisplayMsg(99)
		exit function
	end select

	asGetData = true

end function
%>

<%
function afDelKaito()
'************************************************************************
'*  関数名　　: afDelKaito() 
'*  版数　　　: 001
'*  機能概要　: 回答削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
Dim xSql

	afDelKaito = false

	xSql = " DELETE FROM KN_回答"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	objConn.execute xSql
	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if
	xSql = " DELETE FROM WM_ファイルアップロード "

	xSql = xSql & "WHERE SESSIONID = " & agStrSessionId & " AND 作成日時 = '" & agstrCreateDate & "'"
	objConn.execute xSql
	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if
	
	apPhase=PHA_DEFAULTScreen	
	if not(asGetGyom()) then exit function
	if not(asGetData()) then exit function
	call asDisplayHTML(apPhase)
	
	afDelKaito = true

end function
%>

<%
function afDelData()
'************************************************************************
'*  関数名　　: afDelData() 
'*  版数　　　: 001
'*  機能概要　: 回答登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
Dim xSql

	afDelData = false

	objConn.BeginTrans

	xSql = " DELETE FROM KN_問合せ"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	xSql = " DELETE FROM KN_問合業務ﾘﾝｸ"
	xSql = xSql & " WHERE 問合ID=" & Request("hidID") 
	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	objConn.CommitTrans
	call asDisplayMsg(5)
	
	afDelData = true

end function
%>

<%
function asGetWMFile()
'************************************************************************
'*  関数名　　: asGetWMFile() 
'*  版数　　　: 001
'*  機能概要　: WKにファイルを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
Dim xSql

	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ファイルアップロード ("
	xSql = xSql & "SESSIONID,作成日時,ファイル名,ファイル) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agstrCreateDate & "',ファイル名,添付ファイル "
	xSql = xSql & "FROM KN_回答 "
	xSql = xSql & "WHERE 問合ID = " & Request("hidID")

	objConn.execute xSql

	if err<>0 then
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit function
	end if

	objConn.CommitTrans
end function
%>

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
		xMsg = "1"
	case 5
		xMsg = "3"
	case 98
		xMsg = "98"
	case 99
		xMsg = "99"
	end select	
	
	%>
	
	<body onload="frmModoru.submit()">
		<form action="Kekka.asp" name="frmModoru">
			<table border="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<input type="hidden"value="<%=xMsg%>" name="resultCd"></td></tr>
			</table>
		</form>
	</body>
	
	</html>
	<% 

End sub
%>