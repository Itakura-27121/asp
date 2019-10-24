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
'*  ファイル名　  : addreshead.asp
'*  機能概要　　　: アドレス帳検索部
'*  備考　　　　　:
'*  更新履歴　　  : 2009/09/01 Rev 9.9.1 新規作成  by 清家
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>
<%
	call asMain()

    'データベース接続解除
	call cfCloseDatabase

Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

	'データベース接続
	if not cfConnectDatabase then
		call csOutputLogTxt(err.number, "asMain(addreshead.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if

	'検索画面表示
	call asHTML()

End Sub
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx			'INDEX用変数
Dim xChk1			'Chkbox用変数
Dim xChk2
Dim xChk3
Dim xChk4
Dim xChk5
Dim xChk6

Call csGetCookie	'Cookie関数の呼び出し
Call csSetCookie	

%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//キーワードを隠し項目にセット
function afSetData1()
{
	document.frmIchiran.hidKeyword.value=frmIchiran.S_Keyword.value;

}

//表示件数を隠し項目にセット
function afSetData2()
{	
	document.frmIchiran.hidHyozikensu.value=frmIchiran.selHyozikensu.value;

}
//絞込みチェックを隠し項目にセット
function afSetData3(intData)
{
	document.frmIchiran.hidKensakuHoho.value=intData;
}
//by Seike
//チェックボックス用データセット
function afSetChkData(intNo)
{
	//外食企業を隠し項目にセット
	if (intNo == 1) {
		if (document.frmIchiran.S_Gkigyo.checked == true) {
			document.frmIchiran.hidSGkigyo.value = 1

		} else {
			document.frmIchiran.hidSGkigyo.value = 0

		}
	}
	//取引先を隠し項目にセット
	if (intNo == 2) {
		if (document.frmIchiran.S_Torihiki.checked == true) {
			document.frmIchiran.hidSTorihiki.value = 1

		} else {
			document.frmIchiran.hidSTorihiki.value = 0		

		}	
	}
	//メーカーを隠し項目にセット
	if (intNo == 3) {
		if (document.frmIchiran.S_Meka.checked == true) {
			document.frmIchiran.hidSMeka.value = 1

		} else {
			document.frmIchiran.hidSMeka.value = 0		

		}	
	}
	//店舗を隠し項目にセット
	if (intNo == 4) {
		if (document.frmIchiran.S_Tenpo.checked == true) {
			document.frmIchiran.hidSTenpo.value = 1

		} else {
			document.frmIchiran.hidSTenpo.value = 0		

		}	
	}
	//営業所を隠し項目にセット
	if (intNo == 5) {
		if (document.frmIchiran.S_Eigyo.checked == true) {
			document.frmIchiran.hidSEigyo.value = 1

		} else {
			document.frmIchiran.hidSEigyo.value = 0		

		}	
	}
	//ユーザを隠し項目にセット
	if (intNo == 6) {
		if (document.frmIchiran.S_User.checked == true) {
			document.frmIchiran.hidSUser.value = 1

		} else {
			document.frmIchiran.hidSUser.value = 0		

		}	
	}
	//さらに絞込み検索を隠し項目にセット
	if (intNo == 7) {
		if (document.frmIchiran.S_Sentaku.checked == true) {
			document.frmIchiran.hidSSentaku.value = 1
			document.frmIchiran.hidSQL1.value=parent.fraMeisai.document.hidSQLHolder.hidSQL1.value
		} else {
			document.frmIchiran.hidSSentaku.value = 0

		}
	}
}
//クッキー値を取得
function asSetCookie()
{
	csSetCookie("DefaultKensu",document.frmIchiran.hidHyozikensu.value);	
}
//クッキー値をセット
function asGetCookie()
{
	if(csGetCookie("DefaultKensu") == 10) {
		document.frmIchiran.hidHyozikensu.value = 10;
		document.frmIchiran.selHyozikensu.selectedIndex = 0;
		
	}else if(csGetCookie("DefaultKensu") == 50 ){
		document.frmIchiran.hidHyozikensu.value = 50;
		document.frmIchiran.selHyozikensu.selectedIndex = 2;
		
	}else if(csGetCookie("DefaultKensu") == 100 ){
	
		document.frmIchiran.hidHyozikensu.value = 100;
		document.frmIchiran.selHyozikensu.selectedIndex = 3;
		
	}else if(csGetCookie("DefaultKensu") == 150 ){
	
		document.frmIchiran.hidHyozikensu.value = 150;
		document.frmIchiran.selHyozikensu.selectedIndex = 4;
		
	}else if(csGetCookie("DefaultKensu") == 200 ){
	
		document.frmIchiran.hidHyozikensu.value = 200;
		document.frmIchiran.selHyozikensu.selectedIndex = 5;
		
	}else {
		document.frmIchiran.hidHyozikensu.value = 20;
		document.frmIchiran.selHyozikensu.selectedIndex = 1;
	}
}
//-->
</script>
<body style="margin:0px;" onload="asGetCookie();document.frmIchiran.submit()">	<%'読み込み終わったら初期条件で明細表示%>
	<%'■ヘッダー部■%>
	<table cellspacing="0" cellpadding="0" border="0" width="750">
		<tr>
			<td>
				<img Src="../image/header/adr-i.gif" WIDTH="776" HEIGHT="55">
			</td>
		</tr>
		<tr>
			<td width="100%">&nbsp;</td>
		</tr>
		<tr>
			<td>
				<table width="750" border="0" cellspacing="0" cellpadding="0"> 
					<tr>
						<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmDefault" target="_parent">
							<td width="15%" align="center">	
								<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85">
							</td>
						</form>
						<td align="right" width="85%&quot;">
							&nbsp;
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
	<%'■検索部■%>
	<table border="0" cellspacing="0" cellpadding="0" width="750px" style="td:width:50px;">
		<form action="addressmeisai.asp" method="post" name="frmIchiran" target="fraMeisai">
			<tr HEIGHT="25">
				<%'■表示件数■%>
			<tr HEIGHT="25">
				<!--Rev9.9.1-->
				<td nowrap width="18%" align="center" valign="middle">
					表示件数
				</td>
				<td nowrap width="*">
					<%
					xChk1=""
					xChk2=""
					xChk3=""
					xChk4=""
					xChk5=""
					xChk6=""
					select case Trim(Request("hidHyozikensu"))
						case "10"
							xChk1="selected"
						case "20"
							xChk2="selected"
						case "50"
							xChk3="selected"
						case "100"
							xChk4="selected"
						case "150"
							xChk5="selected"
						case "200"
							xChk6="selected"
					end select
					%>
					<select name="selHyozikensu" style="width:50px;" onchange="afSetData2();asSetCookie();">
						<option name="Ken10" value=10 <%=xChk1%>>10</option>
						<option name="Ken20" value=20 <%=xChk2%>>20</option>
						<option name="Ken50" value=50 <%=xChk3%> >50</option>
						<option name="Ken100" value=100 <%=xChk4%> >100</option>
						<option name="Ken150" value=150 <%=xChk5%> >150</option>
						<option name="Ken200" value=200 <%=xChk6%> >200</option>
					</select>件
				</td>
			</tr>
			<%'■キーワード　検索条件■%>
			
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					キーワード
				</td>
				<td nowrap width="*" align="left">
					<input type="text" name="S_Keyword" value="<%=Request("hidKeyword")%>" size="60" maxlength="40" 
								onchange="afSetData1()">&nbsp;&nbsp;
					<% 
					select case Trim(Request("hidKensakuHoho")) 
						case "0"
							xChk1="checked"
							xChk2=""
						case else
							xChk1=""
							xChk2="checked"
					end select
					%>
					<input type="radio" name="rdoJoken" value="0" onclick="afSetData3(0)" <%=xChk1%>>
					AND&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
					<input type="radio" name="rdoJoken" value="1" onclick="afSetData3(1)" <%=xChk2%>>
					OR&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
				</td>
			</tr>

			
			<%'■検索項目■%>
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					&nbsp;
				</td>
				<%
				select case Trim(Request("hidSGkigyo"))
					case "1" 
						xChk1 = "checked"
					case else
						xChk1 = ""
				end select
						
				select case Trim(Request("hidSTorihiki"))
					case "1" 
						xChk2 = "checked"
					case else
						xChk2 = ""
				end select
						
				select case Trim(Request("hidSMeka"))
					case "1" 
						xChk3 = "checked"
					case else
						xChk3 = ""
				end select
						
				select case Trim(Request("hidSTenpo"))
					case "1" 
						xChk4 = "checked"
					case else
						xChk4 = ""
				end select
						
				select case Trim(Request("hidSEigyo"))
					case "1" 
						xChk5 = "checked"
					case else
						xChk5 = ""
				end select
						
				select case Trim(Request("hidSUser"))
					case "1" 
						xChk6 = "checked"
					case else
						xChk6 = ""
				end select
				%>
				<td>
					<input type="checkbox" name="S_Gkigyo" value="0" onclick="afSetChkData(1)" <%=xChk1%>>外食企業&nbsp;
					<input type="checkbox" name="S_Torihiki" value="0" onclick="afSetChkData(2)" <%=xChk2%>>取引先&nbsp;&nbsp;
					<input type="checkbox" name="S_Meka" value="0" onclick="afSetChkData(3)" <%=xChk3%>>メーカー&nbsp;
					<input type="checkbox" name="S_Tenpo" value="0" onclick="afSetChkData(4)" <%=xChk4%>>店舗&nbsp;&nbsp;&nbsp;
					<input type="checkbox" name="S_Eigyo" value="0" onclick="afSetChkData(5)" <%=xChk5%>>営業所&nbsp;&nbsp;
					<input type="checkbox" name="S_User" value="0" onclick="afSetChkData(6)" <%=xChk6%>>ユーザ&nbsp;&nbsp;
				</td>
			</tr>
			<%'■絞込み　検索ボタン■%>
			<tr HEIGHT="25">
				<td nowrap width="18%" align="center" valign="middle">
					&nbsp;
				</td>
				<%
				select case Trim(Request("hidSSentaku"))
					case "1" 
						xChk1 = "checked"
					case else
						xChk1 = ""
				end select
				%>
				<td nowrap width="*" align="center" valign="middle">
					<table valign="middle">
						<tr nowrap >
							<td valign="middle">
								<input type="checkbox" name="S_Sentaku" value="0" onclick="afSetChkData(7);" <%=xChk1%>>
								検索結果から、さらに絞り込み検索&nbsp;&nbsp;&nbsp;&nbsp;				
							</td>
							<td>
								<input type="image" src="../Image/button/kensaku.gif" name="search" onclick="hidKensakuJoken.value=1;asSetCookie();" alt="検索" value="検索" WIDTH="85" HEIGHT="27">
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<%'■明細部渡し用隠し項目■%>
			<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
			<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
			<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
			<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
			<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
			<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
			<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
			<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
			<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
			<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
			<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		</form>
	</table>
</body>
</html>
<%

End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 版数を001とする by 土井
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>