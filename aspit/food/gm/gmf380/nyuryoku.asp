<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : nyuryoku.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 大谷
'*				 : 2001/03/30 Ver 002 画面レイアウト変更　by　山村
'*				 : 2001/04/17 Ver 003 METAﾀｸﾞの位置変更　by 林田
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

//登録前チェック(検索ボタン押下時)
function afAddDataChk(apTikuCD)
{
	
	if (parent.fraMeisai.document.frmMeisai.hidRecCnt.value>23) {
		alert("1ページにつき25件まで更新可能です");
		return false;
	}

	//マスタから表示した行に同一地区が存在したらエラー
	for (var i=0; i<=parent.fraMeisai.document.frmMeisai.hidMRecCnt.value; i++){
		if (parent.fraMeisai.document.frmMeisai.elements["hidTikuCd" + i].value == apTikuCD){
			alert("既に登録されています");
			return false;
		}
	}	


	//追加した行に同一地区が存在したらエラー
	var apIdx = i;
	while (apIdx <= parent.fraMeisai.document.frmMeisai.hidRecCnt.value){
		//登録行か？
		if (parent.fraMeisai.document.frmMeisai.elements["hidTikuCd" + apIdx].value == apTikuCD){
			alert("既に追加されています");
			return false;
		}
		apIdx++;
	}


	//納品日の選択チェック
	if ((frmNyuryoku.selNohinbi1.value == 0) && 
	    (frmNyuryoku.selNohinbi2.value == 0) && 
	    (frmNyuryoku.selNohinbi3.value == 0) && 
	    (frmNyuryoku.selNohinbi4.value == 0) && 
	    (frmNyuryoku.selNohinbi5.value == 0) && 
	    (frmNyuryoku.selNohinbi6.value == 0) && 
	    (frmNyuryoku.selNohinbi7.value == 0)){

		alert("納品日を選択してください");
		return false;
	
	}

	return true;
}


//明細更新(画面)
function afUpdMeisai(apPhase,aplngRecCnt,apTikuCD,apTikuNm)
{

	//納品日の選択チェック
	if ((frmNyuryoku.selNohinbi1.value == 0) && 
	    (frmNyuryoku.selNohinbi2.value == 0) && 
	    (frmNyuryoku.selNohinbi3.value == 0) && 
	    (frmNyuryoku.selNohinbi4.value == 0) && 
	    (frmNyuryoku.selNohinbi5.value == 0) && 
	    (frmNyuryoku.selNohinbi6.value == 0) && 
	    (frmNyuryoku.selNohinbi7.value == 0)){

		alert("納品日を選択してください");
		return false;
	
	}


	Nohinbi = new Array(7);
	Yobi = new Array(7);
	
	Nohinbi[1] = Number(frmNyuryoku.selNohinbi1.value);
	Nohinbi[2] = Number(frmNyuryoku.selNohinbi2.value);
	Nohinbi[3] = Number(frmNyuryoku.selNohinbi3.value);
	Nohinbi[4] = Number(frmNyuryoku.selNohinbi4.value);
	Nohinbi[5] = Number(frmNyuryoku.selNohinbi5.value);
	Nohinbi[6] = Number(frmNyuryoku.selNohinbi6.value);
	Nohinbi[7] = Number(frmNyuryoku.selNohinbi7.value);
	
	for (var i=1; i<=7; i++){
		
		switch (Nohinbi[i]) {
		case 0:
		    Yobi[i] = "　";
		    break;
		case 1:
		    Yobi[i] = "日";
		    break;
		case 2:
		    Yobi[i] = "月";
		    break;
		case 3:
		    Yobi[i] = "火";
		    break;
		case 4:
		    Yobi[i] = "水";
		    break;
		case 5:
		    Yobi[i] = "木";
		    break;
		case 6:
		    Yobi[i] = "金";
		    break;
		case 7:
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

	//削除行の場合、更新行（Moccasin）に戻す
//	if (parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value == 4){
		parent.fraMeisai.trDataRow<%= Request("hidIndex") %>.style.backgroundColor = "Moccasin";
//	}

	//登録行の場合、追加HTMLの書き換えを行う
	if ((parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value == 1)||
		(parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value == 4)){
		if (parent.fraMeisai.afChange_AddMeisai(apTikuCD,apTikuNm,
			Nohinbi[1],Nohinbi[2],Nohinbi[3],Nohinbi[4],Nohinbi[5],Nohinbi[6],Nohinbi[7],
			<%=Request("hidIndex")%>,0)==false){
			return false;
		}
	}


	
	//更新フェイズ変更 
	if ((parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value != 1) && 
		(parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value != 4)){
		parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value = 2;
	}else{
		parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value = 1;
	}
	
	
	parent.fraMeisai.document.frmMeisai.hidUpFlg.value  = 1;
	document.frmNyuryoku.submit();
	


	return true;
}

//明細削除(画面)
function afDeleteMeisai(aplngRecCnt,apTikuCD,apTikuNm)
{
	
	//指定行を削除行（灰色）に
	parent.fraMeisai.trDataRow<%= Request("hidIndex") %>.style.backgroundColor = "Gray";

	//登録行の場合、追加HTMLの書き換えを行う
	if ((parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value == 1)||
		(parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value == 4)){

		if (parent.fraMeisai.afChange_AddMeisai(apTikuCD,apTikuNm,
			frmNyuryoku.selNohinbi1.value,frmNyuryoku.selNohinbi2.value,
			frmNyuryoku.selNohinbi3.value,frmNyuryoku.selNohinbi4.value,
			frmNyuryoku.selNohinbi5.value,frmNyuryoku.selNohinbi6.value,
			frmNyuryoku.selNohinbi7.value,<%=Request("hidIndex")%>,1)==false){
			return false;
		}
	}


	//更新フェイズ変更 
	if (parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value == 1){
		parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value = 4;
	}else{
		parent.fraMeisai.document.frmMeisai.hidUpdPhase<%= Request("hidIndex") %>.value = 3;
	}	
	parent.fraMeisai.document.frmMeisai.hidUpFlg.value  = 1;

	//入力部のフェイズ変更
	document.frmNyuryoku.hidPhase.value=0;

	document.frmNyuryoku.submit();

	return true;

}



//営業所名取得失敗時、明細画面の変更処理
function afRedraw_fraMeisai()
{
	parent.fraMeisai.location.href="../null.asp";
}

-->
</script>
</head>

<%
Dim agstrTblData()			'検索結果データ
Dim aglngRcdNum				'レコードナンバー
Dim aglngTotalData			'検索データ総数
Dim agblnResultFlg			'検索結果フラグ
Dim aglngHyojiKensu			'検索結果表示件数
	
Dim aglngGyoshaCd			'業者コード
Dim aglngKigyoCd			'企業コード
	
Dim aglngTikuCd				'地区コード
Dim agstrTikuNm				'地区名
Dim agintNohinbi(7)			'納品日1～7
	
Dim agintPhase				'明細行の状態（0:未更新行 1:追加行 2:更新行 3:削除行 4:追加した行を削除）		
Dim aglngRecCnt				'明細表示行数
Dim agintI					'ﾙｰﾌﾟｶｳﾝﾀ
Dim agintChangeGyo			'更新明細行
Dim agintPhase_Tuika		'追加時のフェイズ（0:初期表示 1:追加 2:重複）

Const agSHORI_ADD   = 0		'登録モード時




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
	aglngGyoshaCd	= Request("hidGyoshaCd")		'業者コード
	aglngKigyoCd	= Request("hidKigyoCd")			'企業コード
	agintChangeGyo	= Request("hidIndex")			'選択行
	aglngRecCnt		= cint(Request("hidRecCnt"))	'明細行件数　
	agintPhase_Tuika= Request("hidPhase_Tuika")
	
	agintPhase	= cint(Request("hidUpdPhase" & agintChangeGyo))	'フェイズ			
	

	'フェイズ
	if (agintPhase = agSHORI_ADD) then

		'◇登録◇
		aglngTikuCd	= Request("selTikuNM")			'地区コード
		agstrTikuNm	= Request("hidTikuNm")			'地区名
		agintNohinbi(1) = Request("selNohinbi1")	'納品日1
		agintNohinbi(2) = Request("selNohinbi2")	'納品日2
		agintNohinbi(3) = Request("selNohinbi3")	'納品日3
		agintNohinbi(4) = Request("selNohinbi4")	'納品日4
		agintNohinbi(5) = Request("selNohinbi5")	'納品日5
		agintNohinbi(6) = Request("selNohinbi6")	'納品日6
		agintNohinbi(7) = Request("selNohinbi7")	'納品日7

		'登録時はM_地区を検索し、データを配列に格納
		if not afGetTikuNm() then exit sub
			
		
		if (agintPhase_Tuika=1) then
			'初期表示以外は重複チェック
			call afAddMasterChk()
			
		end if
		
	else
	
		'◇更新◇
		aglngTikuCd	= Request("hidTikuCd" & agintChangeGyo)			'地区コード
		agstrTikuNm	= Request("hidTikuNm" & agintChangeGyo)			'地区名
		agintNohinbi(1) = Request("hidNohin1_" & agintChangeGyo)	'納品日1
		agintNohinbi(2) = Request("hidNohin2_" & agintChangeGyo)	'納品日2
		agintNohinbi(3) = Request("hidNohin3_" & agintChangeGyo)	'納品日3
		agintNohinbi(4) = Request("hidNohin4_" & agintChangeGyo)	'納品日4
		agintNohinbi(5) = Request("hidNohin5_" & agintChangeGyo)	'納品日5
		agintNohinbi(6) = Request("hidNohin6_" & agintChangeGyo)	'納品日6
		agintNohinbi(7) = Request("hidNohin7_" & agintChangeGyo)	'納品日7		
	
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
'*  更新履歴　: 2000/02/25 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim apintCnt


%>
	<center>
<%	if (agintPhase = agSHORI_ADD) then 
		select case agintPhase_Tuika
		case 0
%>
			<!--初期表示-->
			<body onload="frmNyuryoku.selTikuNM.focus();">
	<%	case 1 %>
			<!--登録-->
			<body onload="parent.fraMeisai.afAddMeisai(
							<%=aglngTikuCd%>,'<%=agstrTikuNm%>',
							<%=agintNohinbi(1)%>,<%=agintNohinbi(2)%>,<%=agintNohinbi(3)%>,
							<%=agintNohinbi(4)%>,<%=agintNohinbi(5)%>,<%=agintNohinbi(6)%>,<%=agintNohinbi(7)%>,
							parent.fraMeisai.document.frmMeisai.hidRecCnt.value);
							parent.fraMeisai.document.frmMeisai.hidUpFlg.value = 1;
							frmNyuryoku.selTikuNM.focus();">
	<%	case 2 %>
			<!--重複-->
			<body onload="alert('既に登録されています');frmNyuryoku.selTikuNM.focus();">
	<%	end select %>

<%	else %>
	<!--更新-->
		<body onload="frmNyuryoku.selNohinbi1.focus();">
<%	end if %>

	<table align ="center">
	<form action="nyuryoku.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	<tr>
	<td>
	
	<!--見出し・明細部-->
	<TABLE WIDTH="700px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width="30%" height=14px align=center>
				<FONT color=white>地区名</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>日</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>月</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>火</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>水</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>木</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>金</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>土</FONT>
			</TD>
			<TD width="14%" height=14px align=center>
				<FONT color=white>&nbsp;</FONT>
			</TD>
		</TR>
		

		<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--地区名-->
			<TD width="30%" height=10px align=left>
				<%if (agintPhase <> agSHORI_ADD) then %>
					<% = agstrTikuNm %>

				<%else %>

					<%if (agintPhase_Tuika=2) then %>

						<select name="selTikuNM" style="WIDTH: 100%">
				<%		agintI = 0
						'地区名称セット
						Do until agintI > ubound(agstrTblData,2) %>
							
							<% if (clng(agstrTblData(0,agintI)) = clng(aglngTikuCd)) then %>
									<option value="<% = agstrTblData(0,agintI) %>" selected><% = agstrTblData(1,agintI) %></option>
								
							<% else %>
									<option value="<% = agstrTblData(0,agintI) %>"><% = agstrTblData(1,agintI) %></option>
							
							<% end if %>
	
							
							<%agintI = agintI + 1
						Loop
						%>			
						</select>
					
					<%else %>

						<select name="selTikuNM" style="WIDTH:100%">
				<%		agintI = 0
						'地区名称セット
						Do until agintI > ubound(agstrTblData,2) %>
							<option value="<% = agstrTblData(0,agintI) %>"><% = agstrTblData(1,agintI) %></option>
							<%agintI = agintI + 1
						Loop
						%>			
						</select>

					
					<%end if %>
				
				<%end if %>
			
			</TD>			
			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<TD width=width="8%" height=10px align=center>
				<select name="selNohinbi<%=agintI%>" style="WIDTH:100%">

				<% for apintCnt = 0 to 7 %>
					<%if (agintPhase = agSHORI_ADD) and (agintPhase_Tuika<>2) then %>

							<option value=<%=apintCnt%>><%=afSetNohinbi(apintCnt)%></option>					
					<% else %>

							
						<% if (apintCnt = cint(agintNohinbi(agintI))) then %>
							<option value=<%=apintCnt%> selected><%=afSetNohinbi(apintCnt)%></option>
							
						<% else %>
							<option value=<%=apintCnt%>><%=afSetNohinbi(apintCnt)%></option>
							
						<% end if %>


					<% end if %>
					
					
						
				<% next %>

				</select>

			</TD>
			<% next %>			
			

			<TD width="14%" height=10px align=center>
			<%	if (agintPhase = agSHORI_ADD) then %>
				<INPUT type="button" value="追加" name=btnTiku style="WIDTH: 50px"
					onclick="if(afAddDataChk(frmNyuryoku.selTikuNM.value)){
							document.frmNyuryoku.hidRecCnt.value=parent.fraMeisai.document.frmMeisai.hidRecCnt.value;
							document.frmNyuryoku.hidPhase_Tuika.value=1;
							document.frmNyuryoku.hidTikuNm.value=frmNyuryoku.selTikuNM[frmNyuryoku.selTikuNM.selectedIndex].text;
							frmNyuryoku.submit();}">
			
			<%	else %>
				<INPUT type="button" value="更新" name=btnTiku style="WIDTH: 45%"  
				onclick="afUpdMeisai(<%=agintPhase%>,<%=aglngRecCnt%>,<%=aglngTikuCd%>,'<%=agstrTikuNm%>');">
<%					'削除されてさらに選択された場合は、削除ﾎﾞﾀﾝを表示しない
					if agintPhase >= "3" then%> 
						<input type="button" value="削除" style="WIDTH: 45%" name="btnTiku" disabled>
<%					else%>
						<input type="button" value="削除" style="WIDTH: 45%" name="btnTiku" 
						onclick="afDeleteMeisai(<%=aglngRecCnt%>,<%=aglngTikuCd%>,'<%=agstrTikuNm%>');">
<%					end if%>
			<%	end if %>
			</TD>
		</TR>
	</TABLE>	
	
	</td>
	</tr>
	<!--明細画面からの引継情報-->
	<INPUT type="hidden" name="hidPhase"	value=0>					<!--更新フェイズ-->
	<INPUT type="hidden" name="hidGyoshaCd" value=<%=aglngGyoshaCd%> >	<!--業者コード-->
	<INPUT type="hidden" name="hidKigyoCd"  value=<%=aglngKigyoCd%>>	<!--企業コード-->
	<INPUT type="hidden" name="hidIndex"	value=<%=aglngRecCnt + 1%>>
	<INPUT type="hidden" name="hidRecCnt"	value=<%=aglngRecCnt%>>		<!--明細表示行数-->
	<INPUT type="hidden" name="hidPhase_Tuika" value=0>					<!--追加フェイズ-->
	
	<INPUT type="hidden" name="hidUpdPhase<%=aglngRecCnt + 1%>"  value=0>
	<INPUT type="hidden" name="hidTikuNm">
	</form>
	</table>


	</center>
	</body>
	</html>


<%

End Sub
%>

<%function afSetNohinbi(apintNohinbi)

	select case apintNohinbi
	case "0"
'	    afSetNohinbi = "選択なし"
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
Function afGetTikuNm()
'************************************************************************
'*  関数名　　: Function afGetTikuNm() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の地区名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apTikuNmCnt	'地区マスタ取得件数

	afGetTikuNm = false

	'SQL作成		
	xStr = "SELECT M_地区.地区CD, M_地区.地区名称 " _
		 & "FROM M_地区 " _
		 & "WHERE M_地区.企業CD = " & aglngKigyoCd & " " _
		 & "ORDER BY M_地区.地区CD"
	

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,apTikuNmCnt,agstrTblData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_TikuNM(SQL_DATA_NONE)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_TikuNM(SQL_NG)
		exit function 
	end select

	afGetTikuNm = true

end Function
%>



<%
Sub asErrorHTML_TikuNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TikuNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
%>
	<body onload="afRedraw_fraMeisai();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red" size="4"><strong>地区マスタにデータがありませんでした</strong></font>
<%	else%>	
<%=xStr%>
		<font color="red" size="4"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>



<%
sub afAddMasterChk()
'************************************************************************
'*  関数名　　: Sub afAddMasterChk() 
'*  版数　　　: 001
'*  機能概要　: 実行前マスタ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/29 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'データベース接続
	call cfConnectDatabase


	'データ重複チェック 
	xStr ="select 企業CD From M_配送基本地区 " 
	xStr = xStr & "where 企業CD = " & aglngKigyoCd & " and "
	xStr = xStr & "仕入先CD = " & aglngGyoshaCd & " and "
	xStr = xStr & "地区CD   = " & Request("selTikuNM")
	

	objRS.Open xStr,objConn

	if objRS.EOF=false then
		agintPhase_Tuika=2
	end if
	
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing

	
end sub
%>