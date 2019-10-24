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
'*  関数名　　: hed.asp() 
'*  版数　　　: 001
'*  機能概要　: 対象店舗表示HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*            : 2005/11/02 Rev 5.11.2 店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ追加対応 by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<%
'変数宣言
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)

Dim agstrSQL
Dim agintError
Dim agstrKekka()
Dim agstrHikisu
Dim agintKigyoCD
	
	call main
	
sub main
	
	agintKigyoCD = Request("selKigyoList")
	apFcOwnerKigyoCd = Session("wk_ComCD")

	'セッションチェック
	if not cfSessionChk then exit sub
	
	if request("hidPhase") <> "" then
		'送信押下時Wk登録
		if WkUpload = false then
			call asDisplayMsg(agintError)
		end if
	end if
	
	'対象店舗検索
	if ChkTenpo = false then
		call asDisplayMsg(agintError)
	else
		'Html作成
		call ULHtml
	end if
	
end sub

function ChkTenpo
'*********************************************************
'*  機能概要		: 選択店舗データ取得＆引数生成
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*********************************************************
	Dim xTemp
	Dim i

	ChkTenpo = false
	
	'セッションチェック
	if not cfSessionChk then exit function
	
	agstrSQL = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗 "
	agstrSQL = agstrSQL & "WHERE 企業CD = " & agintKigyoCD & " and 店舗区分 = 0 "
	agstrSQL = agstrSQL & "AND FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd
	'業態・店舗選択時
	if Request("selGyotai") <> "" and  Request("selTenpo") <> "" then
		agstrSQL = agstrSQL & " AND (業態CD IN (" & Request("selGyotai") & ") "
		agstrSQL = agstrSQL & " OR RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) "
		agstrSQL = agstrSQL & " IN (" & Request("selTenpo") & ")) "
	else
		'業態選択時
		if Request("selGyotai") <> "" then
			agstrSQL = agstrSQL & " AND 業態CD IN (" & Request("selGyotai") & ") "
		end if
		'店舗選択時
		if Request("selTenpo") <> "" then
			agstrSQL = agstrSQL & " AND RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) "
			agstrSQL = agstrSQL & " IN (" & Request("selTenpo") & ") "
		end if
	end if
	agstrSQL = agstrSQL & " ORDER BY M_店舗.店舗CD "
	
	select case cfMkArraySearchData(agstrSQL,xtemp,agstrKekka,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
		agintError = 1
		exit function
	case SQL_NG
		agintError = 4
		exit function
	end select

	agstrHikisu = agstrKekka(0,0)
	for i = 1 to ubound(agstrKekka,2)
		agstrHikisu = agstrHikisu & "," & agstrKekka(0,i)
	next
	
	ChkTenpo = true
end function
%>
<%
function WkUpload
'*********************************************************
'*  機能概要		: WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞに登録
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*                  : 2005/11/02 Rev 5.11.2 店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ追加対応 by 安倍
'*********************************************************
	Dim apTenpo 
	Dim aparrTenpo
	Dim i
	Dim apintRecCont
	Dim apTableName
	
	WkUpload = false
	
	'セッションに作成日付を持たせる
	Session("CreateDate") = cfSetDatetime()
	' セッション変数から対象テーブルを設定
	If Session("UploadFileName") = "tenpomenu" Then
		apTableName = "WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ"
	Else
		apTableName = "WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ"
	End If
	
	'店舗CDを配列に格納
	apTenpo = request("hidTenpoCD")
	aparrTenpo = split(apTenpo,",")
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(4)
		exit function
	end if
	
	objConn.BeginTrans							'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	for i = 0 to ubound(aparrTenpo)
		agstrSQL = "insert into " & apTableName & " (SESSIONID,作成日付,企業CD,店舗CD)"
		agstrSQL = agstrSQL & " values "
		agstrSQL = agstrSQL & "('" & session.SessionID & "','" & Session("CreateDate") & "',"
		agstrSQL = agstrSQL & "" & agintKigyoCD & ",'" & aparrTenpo(i) & "')"
		
		'SQL実行
		objConn.EXECUTE agstrSQL,apintRecCont
		if err<>0 then
			agintError = 99
			objConn.RollbackTrans				'ﾛｰﾙﾊﾞｯｸ
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
	next
	
	objConn.CommitTrans							'ｺﾐｯﾄ
	'データベース接続解除
	call cfCloseDatabase
	
	WkUpload = true
	
end function
%>
<%
sub ULHtml
'*********************************************************
'*  機能概要		: 更新対象店舗名称表示
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*********************************************************
Dim i
%>
<%if request("hidPhase") <> "" then%>
	<body onload="parent.fraList.document.frmUpLoad.submit();">
<%else%>
	<body onload="document.frmHed.submit()">
<%end if%>
		<form method="post" name="frmHed" target="fraList" action="list.asp">
		<center>
		<table border="0" width="100%" height="85%" cellspacing="0" cellpadding="0">
		<tr><td>
		<div id="Layer_Top" style=" position:absolute; width: 100%; height: 100%;  top: 0 left: 0;">
			<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="260px" colspan="2" align="center">
						<font color="white">更新対象</font>
						<input type="hidden" name="hidTenpoCD" value="<%=agstrHikisu%>">
					</td>
				</tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" align="center" nowrap>
						<font color="white">店舗コード</font>
					</td>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="200px" align="center">
						<font color="white">店舗名称</font>
					</td>
				</tr>
			</table>
		</div>
		</td></tr>
		<tr><td height="100%">
		<div id="Layer_Bottom" style="position:absolute; width: 100%; overflow: auto; height: 100%; top: 45;">
			<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<%do until i > ubound(agstrKekka,2)%>
					<tr>
						<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>" width="60px" nowrap>
							<font color="black"><%=agstrKekka(0,i)%></font>
						</td>
						<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px">
							<font color="black"><%=agstrKekka(1,i)%></font>
						</td>
					</tr>
					<%i = i + 1%>
				<%loop%>
			</table>
		</div>
		<input type="hidden" name="selKigyoList" value="<%=Request("selKigyoList")%>">
		<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
		<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
		</td></tr>
		</table>
		</center>
		</form>
	</body>
	</html>
<%
end sub
%>
<%
sub asDisplayMsg(xComment)
'*********************************************************
'*  機能概要		: エラーメッセージ表示
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*********************************************************
Dim xMsg

select case xComment
case 1
	xMsg = "店舗マスタが設定されていません"
case 2
	xMsg = "業態マスタが設定されていません"
case 3
	xMsg = "コントロールマスタが設定されていません</br>管理者に連絡してください"
case 4
	xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
end select
%>
<body onload="document.frmNull.submit()">
	<form method="post" id="idUpLoad" name="frmUpLoad" action="list.asp" target="fraList">
	<table width="100%" height="100%">
	<tr align="center">
	<td>
		<table>
		<tr>
			<td align="center" valign="center">
				<font color="red"><strong><%=xMsg%></strong></font>
			</td>
		</tr>
		</table>
	</td>
	</tr>
	</table>
	</form>
	<form method="post" target="fraList" action="../null.asp" name="frmNull">
	</form>
</body>
</html>
<%
end sub
%>
