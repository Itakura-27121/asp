<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 商品規格書出力の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2009/05/22 Rev 9.5.22 新規作成  by tamura
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">

<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">

</head>
	<script language="JavaScript">
	<!--
	function asOnClick(){
		window.parent.opener.ajITFDecision(frmSelITF.selITF.value)
		parent.close
	}

	-->
	</script>
<%
	Dim agItdInfoCnt
	Dim agItdInfo()
	Dim agstrTraderCd
	Dim agstrMakerCd
	Dim agstrMakerPrivateCd
	Dim agstrCommonItemCd

	'メイン
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	agstrTraderCd = Request("hidTraderCd")                                  '業者CD
	agstrMakerCd = Request("hidMakerCd")                                    'メーカーコード
	agstrMakerPrivateCd = Request("hidMakerPrivateCd")                      'メーカープライベートコード
	agstrCommonItemCd = Request("hidCommonItemCd")                          '共通商品コード
	
'	Response.Write("[" &agstrTraderCd & "," & agstrMakerCd & "," & agstrMakerPrivateCd & "," & agstrCommonItemCd & "]")

	
	
	'ITF情報取得
	if afGetITF() = false then
		exit sub
	end if
		
	%>
		<center>
		<body>
		<form action="meisai.asp" method="POST" name="frmSelITF" target="fraMeisai">
			<table width="100%" height="100%">
			<tr height="60%" valign="bottom"><td>
				<table width="220px" class="tblTitle">
					<tr>
						<td width="80px" nowrap class="tdHead" align="center">
							<font color=white>ITFコード</font>
						</td> 
						<td nowrap class="tdData">
							<select name="selITF" style="WIDTH:390px" size="1">
							<%	Call csMakeList(agItdInfo,0,1,null,false,agItdInfoCnt) %>
							</select>
						</td>
					</tr>
				</table>
				</td>
			</tr>
				<tr>
<!--					<td align="center" colspan="2" nowrap class="tdData">-->
					<td align="center" colspan="2" nowrap>
						<input type ="button" value="決定" style="WIDTH:100px;height:30px;" onclick="asOnClick();" id=button1 name=button1>
					</td>
				</tr>
			</table>
		</form>
		</center>
		</body>
		</html>
	<%
end sub

function afGetITF()
'************************************************************************
'*  関数名      : afGetITF
'*  版数        : 001
'*  機能概要    : ワーク作成（空行）　
'*  引数        : 無し
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴　	: 2009/05/22 Rev 9.5.22 新規作成  by tamura
'************************************************************************
	Dim xSql
	
	afGetITF = false

	xStr = xStr & "SELECT M_FDBITF情報.ITFコード,  "
	xStr = xStr & " M_FDBITF情報.ITFコード + '(' + M_FDBITF情報.商品名・長 + ')' "
	xStr = xStr & "FROM  "
	xStr = xStr & " M_FDBITF情報 "
	xStr = xStr & "WHERE "
	xStr = xStr & " M_FDBITF情報.業者CD = " & agstrTraderCd & " "
	xStr = xStr & " AND M_FDBITF情報.メーカーコード = '" & agstrMakerCd & "' "
	xStr = xStr & " AND M_FDBITF情報.メーカープライベートコード = '" & agstrMakerPrivateCd & "' "
	xStr = xStr & " AND M_FDBITF情報.共通商品コード = '" & agstrCommonItemCd & "' "
	xStr = xStr & "ORDER BY "
	xStr = xStr & " M_FDBITF情報.ITFコード" 
	
'	Response.Write("[" & xStr & "]")
'	exit function
	
	Select Case cfMkArraySearchData(xStr,agItdInfoCnt,agItdInfo,true)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetITF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf030")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		call asErrorHTML(99)
		exit function		
	end select
	
	afGetITF = true
	
end function
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : apintError :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2009/05/22 Rev 9.5.22 新規作成  by tamura
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

	'HTML作成
%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	<tr align="center">
		<td>
		<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()">
	</td></tr>
	</table>
	</center>
	</body>
	</html>
<%

end sub
%>