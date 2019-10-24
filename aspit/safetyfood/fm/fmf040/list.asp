<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: マスタメンテの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
<% call csFuncToHankaku %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncChkZenkaku %>


//検索範囲From＆Toのチェック
function afChkFromTo(xflg)
{	
	if (afChkStrBlk(frmSearch.txtKensaku,'検索文字',255,false,true)==false){return false;}
	

	return true;
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//明細部にデータを送る
function asDataSendstr(apintKaiinCd)
{
	//明細表示用
	frmMeisai.txtKaiinCd.value = apintKaiinCd;
}

function asDataSendKigyou(apintKigyoCd)
{
	//明細表示用
	frmMeisai.txtKigyoCd.value = apintKigyoCd;
}
function asDataSendhidPhase(apintCd)
{
	//明細表示用
	frmMeisai.hidPhase.value = apintCd;
}
//新規時はデータを0クリアー
function asDataSendZero()
{
	//明細表示用
	frmMeisai.txtKaiinCd.value = "0";
}
//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ	
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalCnt		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt		    'カウンタ
	Dim agintHyoujiKensu	'表示件数
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrKensakuNm		'検索条件名称
	
	'メイン
	call asMain

Sub asMain()
	Dim xTable
	Dim xJotaiKbn
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
		'HTML文作成
		%>
	<body>
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
			
			<table  >
			<tr  > 
				<td  width="218" >
				</td><td style="tblCommand">
				<input type="button" align="right" value="新規登録" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="btnInput" onclick="asDataSendhidPhase(3);asDataSendKigyou(0); asDataSendZero();frmMeisai.submit()">
				</td>
			</tr>
						
			<tr>
				<td>
				<font color="black">検索キーワード</font>
				</td>
			</tr>
			

			</table>
			
			<tr>
			<td nowrap width="30%" class="tdHead .font01">
				<input type="text" name="txtKensaku" style="HEIGHT: 20px; WIDTH: 300px" value ="<%= Request("txtKensaku")%>">
			</tr>
			
			<table NOWRAP style="HEIGHT: 20px; WIDTH: 338px">
				<tr><td NOWRAP>
					<% if request("rdokaiinFlg") = "0" then %>
					<td><input type="checkBox" name="rdokaiinFlg" value="0" checked >会員様名称
					<% else %>
					<td><input type="checkBox" name="rdokaiinFlg" value="0" >会員様名称
					<% end if %>

					<% if request("rdoKigyouNmFlg") = "0" then %>
					<input type="checkBox" name="rdoKigyouNmFlg" value="0" checked>企業名称
					<% else %>
					<input type="checkBox" name="rdoKigyouNmFlg" value="0" >企業名称
					<% end if %>
					
					</td><td>　</td><td>　</td>
					<td><input type="button" align="right" value="検索" style="HEIGHT: 25px; WIDTH: 80px" onclick=" if (afChkFromTo()){asSetCookie(20);frmSearch.submit();}" id="button1" name="btnSearch"></td>

				</td></tr>
			</table>
					
		<p>
			</form></center>
	</body>
</html>

	
	<%
	
	if Request("hidKensakuHoukou") = "" then
	%>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="txtKaiinCd" value="0">
		<input type="hidden" name="txtKigyoCd">  
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
		<input type="hidden" name="hidPhase" value="0">

	</form>
	<%
		exit sub
	end if		
	
	
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
		
	'検索範囲設定
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = 1
	end if
	if Request("txtTo")="" then
		aglngTo = 99999999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKensaku")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKensaku")
	end if
	
	if Request("rdoKigyouNmFlg")<>"0" and Request("rdokaiinFlg") <> "0" then 
		'call asDisplayMsg(1)
		'exit sub
	end if

	

	xStr = " SELECT M_FDBﾕｰｻﾞ.ﾕｰｻﾞID, M_FDBﾕｰｻﾞ.ﾕｰｻﾞ名, M_FDBﾕｰｻﾞ.企業CD, M_FDBﾕｰｻﾞ.企業名称, M_FDBﾕｰｻﾞ.ﾊﾟｽﾜｰﾄﾞ, M_FDBﾕｰｻﾞ.利用者区分 "
	xStr = xStr & "FROM M_FDBﾕｰｻﾞ "
	
	if Request("rdokaiinFlg") = "0" and Request("rdoKigyouNmFlg")<>"0" then
		
		xStr = xStr & " WHERE M_FDBﾕｰｻﾞ.ﾕｰｻﾞ名 like '%" & agstrKensakuNm & "%'"
	elseif Request("rdokaiinFlg") <> "0" and Request("rdoKigyouNmFlg")="0" then
		
		xStr = xStr & " WHERE M_FDBﾕｰｻﾞ.企業名称 like '%" & agstrKensakuNm & "%'"
	elseif Request("rdokaiinFlg") = "0" and Request("rdoKigyouNmFlg")="0" then
		
		xStr = xStr & " WHERE M_FDBﾕｰｻﾞ.ﾕｰｻﾞ名 like '%" & agstrKensakuNm & "%' or M_FDBﾕｰｻﾞ.企業名称 like '%" & agstrKensakuNm & "%'"
	end if
		xstr = xstr & " ORDER BY M_FDBﾕｰｻﾞ.企業CD, M_FDBﾕｰｻﾞ.ﾕｰｻﾞID"
	
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(15),aglngRcdNum,aglngTotalCnt,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
	case SQL_NG
	'エラー時
		call asDisplayMsg(9)
	case else
	'HTML文作成
	

		call asEdithtml
		
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
		<tr>
				<td height="27px" valign="top" align="right" width="30%">
		<%
		if agstrResultFlg <> BUTTON_NEXT then
		%>
		
			
					<input  type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();">
		<%

		end if
		%></td><td height="27px" valign="top" align="right" width="15%"></td>
			<td align="left"  height="27px" valign="top" width="30%">
		<%
		
		if agstrResultFlg <> BUTTON_BACK then
		%>		
					<input type="button"  value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();">
		<%
		end if
		%></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<%= aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%= agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<%= aglngFrom %>">
		<input type="hidden" name="txtTo" value="<%= aglngTo %>">
		<input type="hidden" name="txtKana" value="<%= agstrKensakuNm %>">
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
		<input type="hidden" name="rdoJtai" value="<%= Request("rdoJtai") %>">
		
		<input type="hidden" name="rdokaiinFlg" value="<%= Request("rdokaiinFlg") %>">
		<input type="hidden" name="rdoKigyouNmFlg" value="<%= Request("rdoKigyouNmFlg") %>">
		<input type="hidden" name="txtKensaku" value ="<%= Request("txtKensaku")%>">
	</form>
</body>
</html>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xFont
%>
	<tr>
			</tr>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="310px" align="center" border="1" cellspacing="1" cellpadding="1">
	<tr>
		<td width="25%" height="15px" align="center" class="tdHead font01"><font color="white">会員様ｺｰﾄﾞ</font></td>
		<td width="34%" height="15px" align="center" class="tdHead font01"><font color="white">会員様名称</font></td>
		<td width="41%" height="15px" align="center" class="tdHead font01"><font color="white">企業名称</font></td></tr>
	<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
	%>
	<tr class="tdData">
		<!--会員コード-->
		<td align="right" width="60px"><a href="javascript:asDataSendKigyou(<%= agstrTblData(2,aglngCnt) %>);asDataSendstr('<%= cstr(agstrTblData(0,aglngCnt)) %>');asDataSendhidPhase(0);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></td>
		<!--会員名称-->
		<td width="130px">&nbsp;<font color="Black"><%= agstrTblData(1,aglngCnt) %></font></td>
		<!--企業名称-->
		<td width="210px" ALIGN="center"><font color="Black"><%= agstrTblData(3,aglngCnt) %></font></td>
	</tr>
	<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
	</table>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="txtKaiinCd" value="0">
		<input type="hidden" name="txtKigyoCd">  
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
		<input type="hidden" name="hidPhase" value="0">

	</form>
	<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データが存在しませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	

%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="txtKaiinCd" value="0">
		<input type="hidden" name="txtKigyoCd">  
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
		<input type="hidden" name="hidPhase" value="0">

	</form>		</form>
		</center>
</body>
</html>
<%
	
end sub
%>

