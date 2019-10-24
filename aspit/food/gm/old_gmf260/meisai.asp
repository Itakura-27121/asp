<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: オーダブックマスタの明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*	更新履歴		 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  更新履歴		 : 2001/11/19 Ver 002 検索条件追加＆仕入先起動対応  by 宮城
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function afBtnSet()
{

	if (frmMeisai.hidBtnMode.value == "選択分"){
	//選択分 → 未選択分
		frmMeisai.hidPhase.value=2;
		frmMeisai.hidBtnMode.value="未選択分";
		
	
	}else{
	//未選択分 → 選択分
		frmMeisai.hidPhase.value=5;
		frmMeisai.hidBtnMode.value="選択分";
	
	}
	

	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
	
}

function afUpdateMsg()
{

	
	frmMeisai.hidUpFlg.value=2;
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;
	
	frmMeisai.submit();		
	
}


function afUpdateMsg()
{

	if (confirm("更新しますか？")==false){
		
		return false;

	}else{
	
		frmMeisai.hidUpFlg.value=2;
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;
	}
	
	frmMeisai.submit();		
	
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}

-->
</SCRIPT>
</HEAD>

<%

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agstrSQL			'SQL文
Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ

Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD OR 業態CD
Dim agstrUserId			'ﾕｰｻﾞｰID
	
Dim agintHyojiKensu		'表示件数
Dim agintHacchu			'発注分類
Dim agintDaibunrui		'大分類CD
Dim agintShiiresaki		'仕入先CD
Dim agintPhase			'フェイズ（0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ表示 5：未選択）
	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agintTenpoKbn		'店舗区分
Dim agintBtnAllFlg		'全件ボタンフラグ	

'2001/11/19	追加 MIYAGI
Dim	agintKidou			'起動元判断フラグ (0:企業 1:仕入先)
Dim agintJyouken		'検索条件 (0:店舗 1:業態)
Dim agstrTaisyoDate		'対象日付(新規登録日)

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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/11/19 Ver 002 検索条件追加＆仕入先起動対応  by 宮城
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'--------------------------追加変更 2001/11/19 miyagi --------------------------
	agstrTaisyoDate = request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) & " " & "00:00:00"
	agintKidou = request("hidKidou")							'起動元判断フラグ
	agintJyouken = request("rdoJyoken")							'検索条件
	
	if request("hidKidou") = 1 then								'--仕入先起動--
		aglngKigyoCd = request("selKigyoList")					'企業CD
		agintShiiresaki = Request("hidKigyoCd")					'仕入先CD
		agintTenpoKbn = 0
	else														'--企業起動--
		agintTenpoKbn = Request("hidTenpoKbn")					'店舗区分
		aglngKigyoCd = Request("hidKigyoCd")					'企業コード
		agintShiiresaki	= afNoSelectSet(Request("selShiire"))	'仕入先コード
	end if
	'---------------------------------- end -------------------------------------
	
	aglngTenpoCd = Request("selTenpoList")					'店舗コードor業態CD
	agstrUserId  = Request("hidUserId")						'ﾕｰｻﾞｰID
	
	agintHyojiKensu = Request("selKensu")					'表示件数
	agintHacchu		= afNoSelectSet(Request("selHacchu"))	'発注分類 
	agintDaibunrui  = Request("selDaibunrui")				'大分類コード
	if agintDaibunrui="NOSELECT" then
		agintDaibunrui = 0
	end if
	
	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintPhase		= Request("hidPhase")					'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrSessionID	= Request("hidSessionID")				'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日付
	agintBtnAllFlg  = Request("hidBtnAllFlg")				'全件ボタンフラグ
	
	
	'最初だけワークにデータ作成
'	if (agintKensakuHoko = "0") and ((agintPhase <= "1") or (agintPhase = "4")) then
'		if not (afCreateWkData()) then 	exit sub
'	end if
	
	if Request("hidFirstFlg") = "0" then
		if not (afCreateWkData()) then 	exit sub
		agintBtnAllFlg  = Request("hidPhase")				'全件ボタンフラグ
	end if
	
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData

	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'②明細表示
		call afGetData
		
	
	'◆更新ボタン
	case "2"
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③更新終了のHTML表示
		call asMsgHTML("更新が終了しました","")

	
	'◆更新後、検索実行
	case "3"
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③検索実行
		call asMsgHTML("","")

	end select

	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/12/12 Ver 002 版数を002とする ページスキップ追加 by 宮城
'************************************************************************
dim i

	'HTML作成
	%>
	
	<BODY OnLoad="CommandRedrawOK();frmMeisai.chkSentaku0.focus();">
	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

	<!--ボタン・件数部-->
	<TABLE  width=890 ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>

			<TD width=28% align=center>　
			</TD>
			<TD width=44% align=center>

<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR><TD width=25%><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					<TD width=50%>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
						</TABLE>	
					</TD>
					<TD width=25%><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					</TR>
				</TABLE>			


<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></TD>
					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR><TD width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></TD>
					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					<TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></TD></TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR><TD width=25% align=right><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD><TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></TD>
					</TR>
				</TABLE>			
<%	
		end select
%>
			</TD>
			<TD width=28% align=left>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD>
						<INPUT type="button" value=<%= Request("hidBtnMode") %> name=btnSentaku style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){afBtnSet()}">
					</TD>
					<% 'if (agintBtnAllFlg = "1") then%>
						<TD>
							<INPUT type="button" value="全件" name=btnSentaku style="WIDTH: 75px" width=75 
							onclick="frmMeisai.hidPhase.value=<%= agintBtnAllFlg %>;frmMeisai.hidKensakuHoukou.value=0;
									 frmMeisai.hidRcdNumber.value=0;frmMeisai.submit();">
						</TD>
					<% 'end if%>
					<TD>
						<INPUT type="reset" value="入力リセット" name=btnReset style="WIDTH: 75px" width=75>
					</TD>
					</TR>
				</TABLE>
					
			</TD>

		</TR>
	
	</TABLE>




	
	<!--見出し・明細部-->
	<TABLE WIDTH="890px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width=150px height=14px align=center >
				<FONT color=white>大分類名</FONT>
			</TD>
			<TD width=140px height=14px align=center>
				<FONT color=white>食材コード</FONT>
			</TD>
			<TD width=200px height=14px align=center>
				<FONT color=white>食材名</FONT>
			</TD>
			<TD width=100px height=14px align=center>
				<FONT color=white>規格</FONT>
			</TD>
			<TD width=40px height=14px align=center>
				<FONT color=white>選択</FONT>
			</TD>
			<TD width=60px height=14px align=center>
				<FONT color=white>優先順位</FONT>
			</TD>
			<TD width=200px height=14px align=center>
				<FONT color=white>仕入先名</FONT>
			</TD>
		</TR>
		
		<%
		agintI = 0
		Do until agintI > ubound(agvalTblData,2)
			%>
			<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
				<!--大分類-->
				<TD width=150px height=10px><% = cfSetSpace(agvalTblData(10,agintI)) %></TD>
				<!--食材CD-->
				<TD width=140px height=10px align=right><% = agvalTblData(5,agintI) %></TD>
				<!--食材名-->
				<TD width=200px height=10px><% = cfSetSpace(agvalTblData(6,agintI)) %></TD>
				<!--規格-->
				<TD width=100px height=10px><% = cfSetSpace(agvalTblData(11,agintI)) %></TD>
				<!--選択-->
				<TD width=40px height=10px align=center>
					<%	if (agvalTblData(12,agintI)="0") then %>
							<INPUT name="chkSentaku<%=agintI%>" type=checkbox value=1 
								onclick="frmMeisai.hidUpFlg.value=1;
										 parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;">
					<%	else %>
							<INPUT name="chkSentaku<%=agintI%>" type=checkbox value=1 
								onclick="frmMeisai.hidUpFlg.value=1;
										 parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;" checked>
					<%	end if %>
					
				</TD>
				<!--優先順位-->
				<TD width=60px height=10px align=center>
					<%	if (agvalTblData(8,agintI) = "9999") then %>
							<INPUT name="txtJuni<%=agintI%>" style="text-align:right" style="WIDTH: 60px" maxlength="4" 
							value="" onchange="frmMeisai.hidUpFlg.value=1;
											  parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1">
					
					<%	else %>
							<INPUT name="txtJuni<%=agintI%>" style="text-align:right" style="WIDTH: 60px" maxlength="4" 
							value="<% = agvalTblData(8,agintI) %>"
							onchange="frmMeisai.hidUpFlg.value=1;
									  parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1">
					<%	end if %>
					
				</TD>
				<!--仕入先名-->
				<TD width=200px height=10px><% = cfSetSpace(agvalTblData(14,agintI)) %></TD>
			</TR>
				
			<%
							  
			agintI = agintI + 1
		Loop
		%>
	</TABLE>

	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>				<!--企業CD-->
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>				<!--ﾕｰｻﾞｰID-->
	
	<INPUT type="hidden" name="selKensu"	 value=<% = agintHyojiKensu %>>			<!--表示件数-->
	<INPUT type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>			<!--店舗CD OR 業態CD-->
	<INPUT type="hidden" name="selHacchu"	 value=<% = agintHacchu %>>				<!--発注分類CD-->
	<INPUT type="hidden" name="selDaibunrui" value=<% = agintDaibunrui %>>			<!--大分類CD-->
	<INPUT type="hidden" name="selShiire"	 value=<% = agintShiiresaki %>>			<!--仕入先CD-->

	<INPUT type="hidden" name="hidPhase" value=<%= agintPhase %>>					<!--ﾌｪｲｽﾞ-->
	<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<INPUT type="hidden" name="hidUpFlg"	 value=0>								<!--更新ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>	<!--明細件数-->
	<INPUT type="hidden" name="hidBtnMode"	 value=<%= Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ-->
	
	<INPUT type="hidden" name="hidSessionID" value=<%= agstrSessionID %>>			<!--ｾｯｼｮﾝID-->
	<INPUT type="hidden" name="hidSysDate"	 value="<%= agstrSysDate %>">			<!--作成日付-->
	<INPUT type="hidden" name="hidTenpoKbn"	 value="<%= agintTenpoKbn %>">			<!--店舗区分-->
	<INPUT type="hidden" name="hidBtnAllFlg" value="<%= agintBtnAllFlg %>">			<!--全件ボタン-->
	
	<!--2001/11/20 追加-->
	<INPUT type="hidden" name="hidKidou" value="<%=agintKidou%>">					<!--起動元判断フラグ-->
	<INPUT type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">				<!--検索条件-->
	<INPUT type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">				<!--検索条件-->
	<!--    END    -->
	
	<%
	for agintI=0 to ubound(agvalTblData,2)
	%>
	
		<INPUT type="hidden" name="hidShokuzaiCd<%=agintI%>" value=<% = agvalTblData(5,agintI) %>>	<!--食材CD-->
		<INPUT type="hidden" name="hidDaibunruiCd<%=agintI%>" value=<% = agvalTblData(9,agintI) %>>	<!--大分類CD-->

	<%
	next
	%>

	
	</form>
	</CENTER>
	
	</BODY>
	

	</HTML>
	
<script language="JavaScript">
<!--
<%
	call csFuncIsCode
%>
function afNumChk()
{

<% 
	 for agintI = 0 to ubound(agvalTblData,2)
%>
		if (csFuncIsCode(document.frmMeisai.txtJuni<%=agintI%>,0)==false){return false};<% 
	 
	 next
	%>
	
	return true;
			
}
function MovePage(xNum)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=<% = agintPhase %>;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
}
-->
</script>
<%
end sub
%>


<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apobjCommand		'ｺﾏﾝﾄﾞ


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afCreateWkData=false
	
	'システム日付・セッションID取得
	agstrSysDate	= cfSetDatetime()	
'	agstrSessionID	= session.SessionID				
	
	if agintJyouken = 0 then
		if agintHacchu = "" then
			call asMsgHTML("発注分類マスタのデータが登録されていません。","検索をやり直してください。")
			exit function
		end if
		if agintShiiresaki = "" then
			call asMsgHTML("店舗仕入先マスタのデータが登録されていません。","検索をやり直してください。")
			exit function		 
		end if
	else
		if agintHacchu = "" then
			call asMsgHTML("業態発注分類マスタのデータが登録されていません。","検索をやり直してください。")
			exit function
		end if
		if agintShiiresaki = "" then
			call asMsgHTML("企業仕入先マスタのデータが登録されていません。","検索をやり直してください。")
			exit function		 
		end if
	end if
	
	
	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'業態ｵｰﾀﾞｰﾌﾞｯｸ更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸWK取得"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD
		.Parameters.Append .CreateParameter("HacchuCd",3,1,,agintHacchu)			'発注分類
		.Parameters.Append .CreateParameter("DaibunruiCd",3,1,,agintDaibunrui)		'大分類CD
		.Parameters.Append .CreateParameter("ShiiresakiCd",3,1,,agintShiiresaki)	'仕入先CD
		.Parameters.Append .CreateParameter("PhaseCd",3,1,,agintPhase)				'ﾌｪｲｽﾞ
		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)		'作成日時
		.Parameters.Append .CreateParameter("Jyouken",3,1,,agintJyouken)			'検索条件 2001/11/19 miyagi
		.Parameters.Append .CreateParameter("TaisyoDate",200,1,19,agstrTaisyoDate)	'検索日時
		.Parameters.Append .CreateParameter("Kidou",3,1,,agintKidou)				'起動元フラグ
		Err.number = 0
		
		
		'実行
		.Execute
		If Err.number <> 0 Then
			call asMsgHTML("データ取得に失敗しました")
			exit function
		End If
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'発注分類マスタにデータナシ
			call asMsgHTML("発注分類マスタのデータが存在しません。","検索をやり直してください。")
			exit function
		
		case 110
			'業態発注分類マスタにデータナシ
			call asMsgHTML("業態発注分類マスタのデータが存在しません。","検索をやり直してください。")
			exit function
			
		case 200
		'大分類マスタにデータナシ
			call asMsgHTML("大分類マスタのデータが存在しません。","検索をやり直してください。")
			exit function
		
		case 300
		'仕入先マスタにデータナシ
			call asMsgHTML("店舗仕入先マスタにデータが存在しません。","検索をやり直してください。")
			exit function
		case 0
				
		case else
		'失敗
			call asMsgHTML("WKテーブルの作成に失敗しました。","" & apobjCommand.Parameters("Return_Value").Value & "")
			exit function		
		end select
		
	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	afCreateWkData=true
	
end function
%>
<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'検索開始レコード位置設定 
	agintRcdCnt = 0
	
	
	select case agintPhase
	'選択のみ表示
	case "1"
		agstrSQL = "SELECT SESSIONID, 作成日時, 企業CD, 店舗CD, 発注分類CD, 食材CD, 食材名称, " _
				 & "優先順位, 新優先順位, 大分類CD, 大分類名称, 規格, 選択, 仕入先CD, 仕入先名称 " _
				 & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ " _
				 & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "' " _
				 & "AND 検索ﾌﾗｸﾞ = 1 " _
				 & "ORDER BY 優先順位, 大分類CD, 中分類CD, 食材CD"
	
	case "2"
	'選択分
		agstrSQL = "SELECT SESSIONID, 作成日時, 企業CD, 店舗CD, 発注分類CD, 食材CD, 食材名称, " _
				 & "優先順位, 新優先順位, 大分類CD, 大分類名称, 規格, 選択, 仕入先CD, 仕入先名称 " _
				 & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ " _
				 & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "' AND 選択 = 1 " _
				 & "ORDER BY 新優先順位, 大分類CD, 中分類CD, 食材CD"
	
	case "4"
	'未選択のみ表示・未選択
		agstrSQL = "SELECT SESSIONID, 作成日時, 企業CD, 店舗CD, 発注分類CD, 食材CD, 食材名称, " _
				 & "優先順位, 新優先順位, 大分類CD, 大分類名称, 規格, 選択, 仕入先CD, 仕入先名称 " _
				 & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ " _
				 & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "' " _
				 & "AND 検索ﾌﾗｸﾞ = 1 " _
				 & "ORDER BY 大分類CD, 中分類CD, 食材CD"
	case "5"
	'未選択のみ表示・未選択
		agstrSQL = "SELECT SESSIONID, 作成日時, 企業CD, 店舗CD, 発注分類CD, 食材CD, 食材名称, " _
				 & "優先順位, 新優先順位, 大分類CD, 大分類名称, 規格, 選択, 仕入先CD, 仕入先名称 " _
				 & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ " _
				 & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "' AND 選択 = 0 " _
				 & "ORDER BY 大分類CD, 中分類CD, 食材CD"

	case else
	'検索・全件
	
		agstrSQL = "SELECT SESSIONID, 作成日時, 企業CD, 店舗CD, 発注分類CD, 食材CD, 食材名称, " _
				 & "優先順位, 新優先順位, 大分類CD, 大分類名称, 規格, 選択, 仕入先CD, 仕入先名称 " _
				 & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ " _
				 & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "' " _
				 & "AND 検索ﾌﾗｸﾞ = 1 " _
				 & "ORDER BY 大分類CD, 中分類CD, 食材CD"
	
	end select
	

	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)
	
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML("検索データはありませんでした","")
	
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")

	case SQL_NG
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		
	'HTML文作成
	case else
		call asEditHTML
	end select
	
end sub
%>


<%
function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークテーブルに新優先順位を更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/15 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintSentaku		'選択区分
Dim apintJuni			'優先順位
Dim apintMeisaiCnt		'明細件数


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afWkUpdate=false
	
	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	
	'明細件数セット
	apintMeisaiCnt = cint(Request("hidMeisaiCnt"))

	
	for agintI = 0 to apintMeisaiCnt
		'選択区分
		if (Request("chkSentaku" & agintI)="") then
			apintSentaku = 0	'未選択
		else
			apintSentaku = 1	'選択
		end if
		
		'明細データセット（食材CD・選択区分・優先順位）
		agstrMeisaiData = agstrMeisaiData & right("             " & Request("hidShokuzaiCd" & agintI),13) & apintSentaku & right("0000" & Request("txtJuni" & agintI),4)
	
	next
	
	'ｵｰﾀﾞｰﾌﾞｯｸ更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸWK更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)		'作成日時
		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD
		.Parameters.Append .CreateParameter("HacchuCd",3,1,,agintHacchu)			'発注分類
		.Parameters.Append .CreateParameter("MeisaiData",200,1,450,agstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,apintMeisaiCnt+1)		'明細カウント
	

		Err.number = 0
		

		'実行
		.Execute
		If Err.number <> 0 Then
			call asMsgHTML("データ取得に失敗しました","")
			exit function
		End If
		
		
	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	afWkUpdate=true
	
end function
%>


<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apobjCommand		'ｺﾏﾝﾄﾞ

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false


	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")


	
	'業態ｵｰﾀﾞｰﾌﾞｯｸ更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸ更新"
		'ﾊﾟﾗﾒｰﾀ設定

		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)		'作成日時
		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD
		.Parameters.Append .CreateParameter("HacchuCd",3,1,,agintHacchu)			'発注分類
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)			'ﾕｰｻﾞｰID
		.Parameters.Append .CreateParameter("Jyouken",3,1,,agintJyouken)			'検索条件 2001/11/19 miyagi

		Err.number = 0
		

		'実行
		.Execute
		If Err.number <> 0 Then
			call asMsgHTML("更新に失敗しました","")
			exit function
		End If
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
			'発注分類マスタにデータナシ
			call asMsgHTML("発注分類マスタのデータが存在しません。","検索をやり直してください。")
			exit function
		case 110
			'業態発注分類マスタにデータナシ
			call asMsgHTML("業態発注分類マスタのデータが存在しません。","検索をやり直してください。")
			exit function
		end select
		
	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	afUpdate=true
	
	
end function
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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
	%>
	<% if (Request("hidUpFlg") = "3") then %>
		<BODY onload="parent.fraKensaku.document.frmKensaku.submit();">
	<% else %>
		<BODY onload="CommandRedrawNone();">
	<% end if%>
	
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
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

<%
function afNoSelectSet(apstrSel)
'************************************************************************
'*  関数名　　: function afNoSelectSet() 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	if (apstrSel = "NOSELECT") then
		afNoSelectSet = 0
	else
		afNoSelectSet = apstrSel
	end if

end function
%>
