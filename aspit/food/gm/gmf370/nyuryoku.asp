<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : nyuryoku.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//明細更新(画面)
function afUpdMeisai()
{

	Nohinbi = new Array(7);
	Yobi = new Array(7);
	
	Nohinbi[1] = frmNyuryoku.selNohinbi1.value;
	Nohinbi[2] = frmNyuryoku.selNohinbi2.value;
	Nohinbi[3] = frmNyuryoku.selNohinbi3.value;
	Nohinbi[4] = frmNyuryoku.selNohinbi4.value;
	Nohinbi[5] = frmNyuryoku.selNohinbi5.value;
	Nohinbi[6] = frmNyuryoku.selNohinbi6.value;
	Nohinbi[7] = frmNyuryoku.selNohinbi7.value;
	
	for (var i=1; i<=7; i++){
		
		switch (Nohinbi[i]) {
		case "0":
		    Yobi[i] = "　";
		    break;
		case "1":
		    Yobi[i] = "日";
		    break;
		case "2":
		    Yobi[i] = "月";
		    break;
		case "3":
		    Yobi[i] = "火";
		    break;
		case "4":
		    Yobi[i] = "水";
		    break;
		case "5":
		    Yobi[i] = "木";
		    break;
		case "6":
		    Yobi[i] = "金";
		    break;
		case "7":
		    Yobi[i] = "土";
		    break;
		}

	}		

	parent.fraMeisai.fntNohinbi1_<%= Request("hidIndex") %>.innerText  = Yobi[1];
	parent.fraMeisai.fntNohinbi2_<%= Request("hidIndex") %>.innerText  = Yobi[2];
	parent.fraMeisai.fntNohinbi3_<%= Request("hidIndex") %>.innerText  = Yobi[3];
	parent.fraMeisai.fntNohinbi4_<%= Request("hidIndex") %>.innerText  = Yobi[4];
	parent.fraMeisai.fntNohinbi5_<%= Request("hidIndex") %>.innerText  = Yobi[5];
	parent.fraMeisai.fntNohinbi6_<%= Request("hidIndex") %>.innerText  = Yobi[6];
	parent.fraMeisai.fntNohinbi7_<%= Request("hidIndex") %>.innerText  = Yobi[7];


	parent.fraMeisai.document.frmMeisai.hidNohin1_<%= Request("hidIndex") %>.value  = Nohinbi[1];
	parent.fraMeisai.document.frmMeisai.hidNohin2_<%= Request("hidIndex") %>.value  = Nohinbi[2];
	parent.fraMeisai.document.frmMeisai.hidNohin3_<%= Request("hidIndex") %>.value  = Nohinbi[3];
	parent.fraMeisai.document.frmMeisai.hidNohin4_<%= Request("hidIndex") %>.value  = Nohinbi[4];
	parent.fraMeisai.document.frmMeisai.hidNohin5_<%= Request("hidIndex") %>.value  = Nohinbi[5];
	parent.fraMeisai.document.frmMeisai.hidNohin6_<%= Request("hidIndex") %>.value  = Nohinbi[6];
	parent.fraMeisai.document.frmMeisai.hidNohin7_<%= Request("hidIndex") %>.value  = Nohinbi[7];		
	
	
		
	parent.fraMeisai.document.frmMeisai.hidUpFlg.value  = 1;
	parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value  = 1;
	
	parent.fraUpdate.location.href="../null.asp";

}


-->
</script>
</head>

<%

dim agintChangeMeisai		'更新明細行
	
Dim aglngKigyoCd			'企業コード
Dim aglngKigyoNm			'企業名
Dim agintNohinbi(7)			'納品日1～7

Dim agintI					'ﾙｰﾌﾟｶｳﾝﾀ
	


	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/02/27 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'セッションチェック
	if not cfSessionChk then exit sub


	'引継情報を変数に格納
	agintChangeMeisai= Request("hidIndex")		'更新明細行
	aglngKigyoCd	= Request("hidKigyoCd" & agintChangeMeisai)		'企業コード
	aglngKigyoNm	= Request("hidKigyoNm" & agintChangeMeisai)		'企業名
	agintNohinbi(1) = cfSetZero(Request("hidNohin1_" & agintChangeMeisai))	'納品日1
	agintNohinbi(2) = cfSetZero(Request("hidNohin2_" & agintChangeMeisai))	'納品日2
	agintNohinbi(3) = cfSetZero(Request("hidNohin3_" & agintChangeMeisai))	'納品日3
	agintNohinbi(4) = cfSetZero(Request("hidNohin4_" & agintChangeMeisai))	'納品日4
	agintNohinbi(5) = cfSetZero(Request("hidNohin5_" & agintChangeMeisai))	'納品日5
	agintNohinbi(6) = cfSetZero(Request("hidNohin6_" & agintChangeMeisai))	'納品日6
	agintNohinbi(7) = cfSetZero(Request("hidNohin7_" & agintChangeMeisai))	'納品日7	

			
	call asEditHTML
	
end sub
%>


<%
Sub asEditHTML
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/25 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim apintCnt
Dim apstrMeisyo

	Select Case Request("hidKBN" & agintChangeMeisai)
	'店舗
	Case 1
		apstrMeisyo = "店舗名"
	'地区
	Case 2
		apstrMeisyo = "地区名"
	'企業
	Case else
		apstrMeisyo = "企業名"
	End Select

%>
	
	<body onload="frmNyuryoku.selNohinbi1.focus();">
	<form action="nyuryoku.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	<center>
	<!--見出し・明細部-->
	<TABLE WIDTH="730px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width=30% height=14px align=center>
				<FONT color=white><%=apstrMeisyo%></FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>日</FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>月</FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>火</FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>水</FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>木</FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>金</FONT>
			</TD>
			<TD width=8% align=center>
				<FONT color=white>土</FONT>
			</TD>
			<TD width=14% align=center>
				<FONT color=white>更新</FONT>
			</TD>
		</TR>
		

		<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--企業名-->
			<TD width=30% align=left><% = aglngKigyoNm %></TD>			
			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<TD width=8% align=center>
				<select name="selNohinbi<%=agintI%>" style="WIDTH: 50px">

				<% for apintCnt = 0 to 7 %>
					
					<% if (apintCnt = cint(agintNohinbi(agintI))) then %>
						<option value=<%=apintCnt%> selected><%=afSetNohinbi(apintCnt)%></option>
						
					<% else %>
						<option value=<%=apintCnt%>><%=afSetNohinbi(apintCnt)%></option>
						
					<% end if %>
						
				<% next %>

				</select>

			</TD>
			<% next %>			
			

			<TD width=14% align=center>
				<INPUT type="button" value="更新" name=btnTenpo align="center" style="WIDTH: 50px; height:20px"	width=50px onclick="afUpdMeisai();">
			</TD>
		</TR>
				
	</form>

	</TABLE>	
	</center>
	
	</body>
	</html>

<%

End Sub
%>

<%function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	select case apintNohinbi
	case "0"
	    afSetNohinbi = ""
	case "1"
	    afSetNohinbi = "日"
	case "2"
	    afSetNohinbi = "月"
	case "3"
	    afSetNohinbi = "火"
	case "4"
	    afSetNohinbi = "水"
	case "5"
	    afSetNohinbi = "木"
	case "6"
	    afSetNohinbi = "金"
	case "7"
	    afSetNohinbi = "土"
	end select

end function%>



