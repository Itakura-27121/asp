<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : nyuryoku.asp
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/04 Rev1.0.0  版数を001とする  by 中本
'*                : 2005/07/12 Rev5.7.12 仕入先配送パターン追加対応 by 安倍
'*                : 2007/06/12 Rev7.6.13 通常配送に全て配送設定無しの設定を可能とする by 安倍
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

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
// 更新履歴: 2005/07/12 Rev5.7.15 by 安倍 仕入先配送パターン追加対応
function afUpdMeisai()
{
	var apNohinCnt=0;
	var apTodayNohinCnt=0;

	// 更新ボタン押下時
	if(frmNyuryoku.hidUpdPhase.value == '2'){
		// 当日納品の設定があるか調べる
		for (var i=0; i<7; i++){
			if (document.frmNyuryoku.chkTodayNohin[i].checked == true){
				document.frmNyuryoku.hidTodayNohin[i].value = i+1;
				apTodayNohinCnt++;
			}else{
				document.frmNyuryoku.hidTodayNohin[i].value = '0';
			}
		}		
	
//		//当日発注のみ指定されている場合は、通常発注に前日発注日をｾｯﾄ
//		if (apTodayNohinCnt!=0  
		// 通常納品も当日納品も全く指定されていない場合は、通常発注に前日発注日をセット
		if (apTodayNohinCnt == 0
			&& eval(document.frmNyuryoku.selNohinbi1.value)==0
			&& eval(document.frmNyuryoku.selNohinbi2.value)==0
			&& eval(document.frmNyuryoku.selNohinbi3.value)==0
			&& eval(document.frmNyuryoku.selNohinbi4.value)==0
			&& eval(document.frmNyuryoku.selNohinbi5.value)==0
			&& eval(document.frmNyuryoku.selNohinbi6.value)==0
			&& eval(document.frmNyuryoku.selNohinbi7.value)==0){
			document.frmNyuryoku.selNohinbi1.focus();
			alert("発注日が指定されていません");
			return false;
		}
		if (confirm("更新しますか？")==false){
			return false;
		}
	}
	// 削除ボタン押下時
	else {
		if(confirm("削除しますか？")==false){
			return false;
		}
	}

	if (document.frmNyuryoku.hidSentaku.value==""){
		document.frmNyuryoku.action = "meisai.asp";
	}
	else{	
		document.frmNyuryoku.action = "meisaia.asp";
	}

	// 明細一覧の表示を"次のデータ"ボタンが押されたときと同じに設定
	document.frmNyuryoku.hidKensakuHoukou.value = 1;
	// 明細一覧の表示位置を現在位置から1ページ分前に戻した件数に設定
	document.frmNyuryoku.hidRcdNumber.value = document.frmNyuryoku.hidRcdNumber.value - document.frmNyuryoku.selKensu.value;
	document.frmNyuryoku.target = "fraMeisai";
	frmNyuryoku.submit();

}

-->
</script>
</head>

<%

dim agintChangeMeisai		'更新明細行
	
Dim aglngKigyoCd			'企業コード
Dim aglngKigyoNm			'企業名
Dim agintNohinbi(7)			'納品日1～7
Dim agintTodayNohinbi(7)	'当日納品日1～7
Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ
Dim aglngHyoujikensu		'明細部に表示件数
Dim	aglngRcdNum
Dim	agintKensakuHoko
Dim aglngTenpoCd			'店舗CD
Dim aglngTikuCd				'営業所CD
Dim aglngKbn				'更新区分
Dim agstrHaisoPatternCd		' 配送パターンCD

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
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'*            : 2005/07/12 Rev5.7.12 仕入先配送パターン追加対応 by 安倍
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	agintChangeMeisai= Request("hidIndex")		'更新明細行
	aglngKigyoCd	= Request("hidKigyoCd" & agintChangeMeisai)		'企業コード
	aglngKigyoNm	= Request("hidKigyoNm" & agintChangeMeisai)		'企業名
	aglngKbn		= Request("hidKBN" & agintChangeMeisai)			'更新区分
	' 配送パターンコード
	agstrHaisoPatternCd = Request("hidHaisoPatternCd" & agintChangeMeisai)
	
	agintNohinbi(1) = cfSetZero(Request("hidNohin1_" & agintChangeMeisai))	'納品日1
	agintNohinbi(2) = cfSetZero(Request("hidNohin2_" & agintChangeMeisai))	'納品日2
	agintNohinbi(3) = cfSetZero(Request("hidNohin3_" & agintChangeMeisai))	'納品日3
	agintNohinbi(4) = cfSetZero(Request("hidNohin4_" & agintChangeMeisai))	'納品日4
	agintNohinbi(5) = cfSetZero(Request("hidNohin5_" & agintChangeMeisai))	'納品日5
	agintNohinbi(6) = cfSetZero(Request("hidNohin6_" & agintChangeMeisai))	'納品日6
	agintNohinbi(7) = cfSetZero(Request("hidNohin7_" & agintChangeMeisai))	'納品日7

	agintTodayNohinbi(1) = cfSetZero(Request("hidTodayNohin1_" & agintChangeMeisai))	'当日納品日1
	agintTodayNohinbi(2) = cfSetZero(Request("hidTodayNohin2_" & agintChangeMeisai))	'当日納品日2
	agintTodayNohinbi(3) = cfSetZero(Request("hidTodayNohin3_" & agintChangeMeisai))	'当日納品日3
	agintTodayNohinbi(4) = cfSetZero(Request("hidTodayNohin4_" & agintChangeMeisai))	'当日納品日4
	agintTodayNohinbi(5) = cfSetZero(Request("hidTodayNohin5_" & agintChangeMeisai))	'当日納品日5
	agintTodayNohinbi(6) = cfSetZero(Request("hidTodayNohin6_" & agintChangeMeisai))	'当日納品日6
	agintTodayNohinbi(7) = cfSetZero(Request("hidTodayNohin7_" & agintChangeMeisai))	'当日納品日7

	aglngHyoujikensu = Request("selKensu") 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
				
	agstrSentaku = Request("hidSentaku")
	
	aglngTikuCd = Request("hidTikuCd" & agintChangeMeisai)
	aglngTenpoCd = Request("hidTenpoCd" & agintChangeMeisai)
			
	'店舗または地区の場合、通常納品未設定時でかつ当日納品も未設定の場合は上位の情報を取得
	if (aglngKbn = "1" or aglngKbn = "2") _
	And (agintNohinbi(1) = 0 AND agintNohinbi(2) = 0 AND agintNohinbi(3) = 0 AND agintNohinbi(4) = 0 AND agintNohinbi(5) = 0 AND agintNohinbi(6) = 0 AND agintNohinbi(7) = 0) _
	And (agintTodayNohinbi(1) = 0 And agintTodayNohinbi(2) = 0 And agintTodayNohinbi(3) = 0 And agintTodayNohinbi(4) = 0 And agintTodayNohinbi(5) = 0 And agintTodayNohinbi(6) = 0 And agintTodayNohinbi(7) = 0) Then
		If agstrHaisoPatternCd = "0" Then
			' 基本配送であるならば
			If afGetDfNohin() = false Then Exit Sub
		Else
			' 基本配送以外の場合
			agintNohinbi(1) = "0"
			agintNohinbi(2) = "0"
			agintNohinbi(3) = "0"
			agintNohinbi(4) = "0"
			agintNohinbi(5) = "0"
			agintNohinbi(6) = "0"
			agintNohinbi(7) = "0"
		End If
	end if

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
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apintCnt
Dim apstrMeisyo

	Select Case Request("hidKBN" & agintChangeMeisai)
	'店舗
	Case 1
		apstrMeisyo = "店舗名"
	'営業所
	Case 2
		apstrMeisyo = "営業所名"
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

			<TD width=10% align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>納品曜日</FONT></TD>			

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
			<TD width=20% align=left rowspan="2"><% = aglngKigyoNm %></TD>			

			<TD width=10% align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>発注曜日</FONT></TD>			

			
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
			
			<TD width=14% align=center rowspan="2">
				<INPUT type="button" value="更新" name=btnTenpo align="center" style="WIDTH: 50px; height:20px"	width=50px onclick="{frmNyuryoku.hidUpdPhase.value='2';afUpdMeisai();}">
				<INPUT type="button" value="削除" name=btnTenpo align="center" style="WIDTH: 50px; height:20px"	width=50px onclick="{frmNyuryoku.hidUpdPhase.value='3';afUpdMeisai();}">
			</TD>
		</TR>

		<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
			<TD width=10% align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>当日納品</FONT></TD>			
			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<TD width=8% align=center>
					<%if cint(agintTodayNohinbi(agintI)) <> 0 then%>
						<input type="checkbox" name="chkTodayNohin" value="<%=agintI%>" checked>
					<%else%>
						<input type="checkbox" name="chkTodayNohin" value="<%=agintI%>">
					<%end if%>
					<INPUT type="hidden" name="hidTodayNohin" value="0">
			</TD>
			<% next %>			
		</TR>
	</TABLE>
	<INPUT type="hidden" name="hidUpFlg"   value="1">
	<INPUT type="hidden" name="hidUpdPhase"		value="">
	<INPUT type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
	<INPUT type="hidden" name="hidTikuCd"	value=<% = aglngTikuCd %>>
	<INPUT type="hidden" name="hidTenpoCd"	value=<% = aglngTenpoCd %>>
	<INPUT type="hidden" name="selKensu"   value="<%=aglngHyoujikensu%>">
	<INPUT type="hidden" name="hidSentaku"		value="<%=agstrSentaku %>">
	<INPUT type="hidden" name="hidKensakuHoukou" value="<%=agintKensakuHoko%>">
	<INPUT type="hidden" name="hidRcdNumber"	value=<%= aglngRcdNum %>>
	<INPUT type="hidden" name="hidKBN"	    value=<% = aglngKbn %>>
	<INPUT type="hidden" name="selHaisoPattern" value="<% = agstrHaisoPatternCd %>" >
	</form>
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
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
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

<%
function afGetDfNohin()
'************************************************************************
'*  関数名　　: function afGetDfNohin() 
'*  版数　　　: 001
'*  機能概要　: 上位の通常発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/01 Ver 001 版数を001とする  by 中本
'*            : 2005/07/12 Rev5.7.12 仕入先配送パターン追加対応 by 安倍
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apintArray()
	Dim apstrSQL

	On Error Resume Next

	afGetDfNohin = false

	apstrSQL = "PM_通常発注情報取得 " _
	         & aglngKigyoCd & "," & Session("wk_ComCD") & "," & aglngTenpoCd & "," & aglngKbn & "," & CInt(agstrHaisoPatternCd)

	'検索データの取得
	select case cfMkArraySearchData(apstrSQL,apintCnt,apintArray,True)
	case SQL_DATA_NONE
		call asMsgHTML("通常発注情報が設定されていません","")
		exit function
	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetDfNohin(nyuryoku.asp)" & ":" & Err.Description, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	case else
		agintNohinbi(1) = apintArray(0,0)	'納品日1
		agintNohinbi(2) = apintArray(1,0)	'納品日2
		agintNohinbi(3) = apintArray(2,0)	'納品日3
		agintNohinbi(4) = apintArray(3,0)	'納品日4
		agintNohinbi(5) = apintArray(4,0)	'納品日5
		agintNohinbi(6) = apintArray(5,0)	'納品日6
		agintNohinbi(7) = apintArray(6,0)	'納品日7	
		agintTodayNohinbi(1)= apintArray(7,0)	'当日納品日7
		agintTodayNohinbi(2)= apintArray(8,0)	'当日納品日7
		agintTodayNohinbi(3)= apintArray(9,0)	'当日納品日7
		agintTodayNohinbi(4)= apintArray(10,0)	'当日納品日7
		agintTodayNohinbi(5)= apintArray(11,0)	'当日納品日7
		agintTodayNohinbi(6)= apintArray(12,0)	'当日納品日7
		agintTodayNohinbi(7)= apintArray(13,0)	'当日納品日7
	end select	
	
	afGetDfNohin = true
	
End function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<BODY onload="">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>
