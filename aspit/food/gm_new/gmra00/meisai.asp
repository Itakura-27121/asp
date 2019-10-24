<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: オーダブック作成の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2003/08/19 Ver 3.8.19 GMR270をｺﾋﾟｰし新規作成  by 藤田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>

<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	if (parent.fraKensaku.document.frmKensaku.hidFormat.value == 1) { 
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	}else{
		parent.fraCommand.location.href="command.asp?hidCommandPhase=3";
	}
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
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
Dim aglngTenpoCd		'店舗CD
Dim agstrUserId			'ﾕｰｻﾞｰID
	
Dim agintHyojiKensu		'表示件数
	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID

'*** 2001/11/21 add start takamatsu ***
Dim agintComType		'利用者区分
Dim agintJyokenKbn		'検索条件
Dim aghidKigyoCd		'企業CD
'*** 2001/11/21 add end takamatsu ***	
Dim agintFormat			'フォーマット

Dim agintTenpoKbn
	
	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 002
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintTenpoKbn = request("hidTenpoKbn")			'店舗区分
	
	aglngKigyoCd = Request("hidKigyoCd")			'企業コード
	aglngTenpoCd = Request("selTenpoList")			'店舗コード
	agstrUserId  = Request("hidUserId")				'ﾕｰｻﾞｰID
	
	agintHyojiKensu = Request("selKensu")			'表示件数
	agintKensakuHoko = Request("hidKensakuHoukou")	'検索方向
	agintRcdNum		= cint(Request("hidRcdNumber"))	'レコードナンバー

	'*** 2001/11/21 add start takamatsu ***
	agintJyokenKbn = Request("hidJyokenKbn")		'検索条件
	agintComType = Session("wk_ComType")			'利用者区分
	if agintComType = CON_SIIRE then '【仕入先】
		aghidKigyoCd = Request("selKigyoList")		'企業コード
	end if
	'*** 2001/11/21 add end takamatsu ***
	agintFormat = Request("hidFormat")				'フォーマット

	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData

	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if not (afUpdate()) then exit sub
		'②明細表示
		call afGetData
			
	'◆仕入先プレビューボタン押下時
	case "2"
		'①データ更新
		if not (afUpdate()) then exit sub
		'②明細表示
		agintKensakuHoko = 1
		agintRcdNum = agintRcdNum - cint(agintHyojiKensu)
		call afGetData
	end select
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	Dim apintFlg
	Dim apstrValue

	'HTML作成
	%>
	
<% if (Request("hidUpFlg")="2") then %>	
	<BODY OnLoad="parent.fraKensaku.document.frmKensaku.submit();">
<% else %>	
	<BODY OnLoad="CommandRedrawOK();frmMeisai.chkShuturyoku0.focus();">
<% end if %>

	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE  width=500 ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>

<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25%>　
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>			
					</TD>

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
					<TD width=25%></TD>
					</TR>
				</TABLE>			


<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="{frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}">

					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>　
					</TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="{frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}">

					</TD>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="{frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}">
					</TD>
					</TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25% align=right>　
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>
					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="{frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}">
					</TD>
					</TR>
				</TABLE>			
<%	
		end select
%>

			</TD>

		</TR>
	
	</TABLE>

	<!--見出し・明細部-->
	<TABLE WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width=300px height=14px align=center >
				<FONT color=white>仕入先名</FONT>
			</TD>
			<TD width=100px height=14px align=center>
				<FONT color=white>出力有</FONT>
			</TD>
			<TD width=100px height=14px align=center>
				<FONT color=white>改ページ有</FONT>
			</TD>
		</TR>
		
		<%
		agintI = 0
		apintFlg = 0
		if agintFormat = 2 then
			apstrValue = "disabled"
		else
			apstrValue = ""
		end if
		Do until agintI > ubound(agvalTblData,2)
			%>
			<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
				<!--仕入先名-->
				<TD width=300px height=10px><% = agvalTblData(1,agintI) %></TD>
				<!--出力の有無-->
				<TD width=100px height=10px align=center>
					<%	if (agvalTblData(3,agintI)="0") then %>
						<INPUT name="chkShuturyoku<%=agintI%>" type=checkbox value=1 
							onclick="frmMeisai.hidUpFlg.value=1;">
					<%	else %>
						<INPUT name="chkShuturyoku<%=agintI%>" type=checkbox value=1 
							onclick="frmMeisai.hidUpFlg.value=1;" checked >
					<%	end if %>
				</TD>
				<!--改ページの有無-->
				<TD width=100px height=10px align=center>
					<%	if (agvalTblData(2,agintI)="0") then %>
							<INPUT name="chkKaipage<%=agintI%>" type=checkbox value=1 
								onclick="frmMeisai.hidUpFlg.value=1;" <%=apstrValue%>>
					<%	else %>
							<INPUT name="chkKaipage<%=agintI%>" type=checkbox value=1 
								onclick="frmMeisai.hidUpFlg.value=1;" <%=apstrValue%> checked>
					<%	end if %>					
				</TD>
			</TR>
				
			<%
			if agintJyokenKbn = "1" then
				if isNull(agvalTblData(4,agintI)) then
					apintFlg = 1
				end if
			end if
			agintI = agintI + 1
		Loop
		%>
	</TABLE>

	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>				<!--企業CD-->
	<INPUT type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>			<!--店舗CD-->
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>				<!--ﾕｰｻﾞｰID-->
	
	<INPUT type="hidden" name="selKensu"	 value=<% = agintHyojiKensu %>>			<!--表示件数-->
	
	<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<% if apintFlg = 1 then %>
		<INPUT type="hidden" name="hidUpFlg"	 value=1>							<!--更新ﾌﾗｸﾞ-->
	<% else%>
		<INPUT type="hidden" name="hidUpFlg"	 value=1>							<!--更新ﾌﾗｸﾞ-->
	<% end if %>
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>	<!--明細件数-->
	
	<INPUT type="hidden" name="hidJyokenKbn" value=<%= agintJyokenKbn %>>			<!--検索条件-->
	<INPUT type="hidden" name="selKigyoList" value=<%= aghidKigyoCd %>>				<!--企業CD-->
	<input type="hidden" name="selHacchu" value="<%=request("selHacchu")%>">
	<INPUT type="hidden" name="hidFormat" value=<%= agintFormat %>>					<!--フォーマット-->
	<%
	for agintI=0 to ubound(agvalTblData,2)
	%>
		<INPUT type="hidden" name="hidShiiresakiCd<%=agintI%>" value=<% = agvalTblData(0,agintI) %>>	<!--仕入先CD-->
	<%
	next
	%>
	<input type="hidden" name="hidTenpoKbn" value="<%=request("hidTenpoKbn")%>">
	
	</form>
	</CENTER>
	
	</BODY>
	

	</HTML>
	
<%
end sub
%>



<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 002
'*  機能概要　: M_店舗仕入先選択・VM_企業仕入先よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	
	'検索開始レコード位置設定 
	agintRcdCnt = 0
	
	'*** 2001/11/21 update start takamatsu ***
	if agintJyokenKbn = "1" then
		agstrSQL = "SELECT VM_企業仕入先.仕入先CD, VM_企業仕入先.仕入先略称, " _
					 & "ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表改ﾍﾟｰｼﾞ有無,1), " _
					 & "ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表出力有無,1), " _
					 & "M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.業態CD " _
					 & "FROM VM_企業仕入先 LEFT JOIN  " _
					 & "(SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ出力.仕入先CD,M_業態ｵｰﾀﾞﾌﾞｯｸ出力.企業CD,M_業態ｵｰﾀﾞﾌﾞｯｸ出力.業態CD,M_業態ｵｰﾀﾞﾌﾞｯｸ出力.OB表改ﾍﾟｰｼﾞ有無,M_業態ｵｰﾀﾞﾌﾞｯｸ出力.OB表出力有無" _
					 & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力" _
					 & " WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ出力.業態CD = " & aglngTenpoCd & " ) M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK " _
					 & "ON (M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.仕入先CD = VM_企業仕入先.仕入先CD) " _
					 & "AND (M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.企業CD = VM_企業仕入先.企業CD) "
		if agintTenpoKbn <> 1 then
			agstrSQL = agstrSQL & " INNER JOIN M_店舗仕入先選択 ON " _
								& " VM_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD " _
		                        & " AND VM_企業仕入先.企業CD = M_店舗仕入先選択.企業CD " 
		end if
		if agintComType = CON_SIIRE then
			agstrSQL = agstrSQL & "WHERE VM_企業仕入先.仕入先CD = " & aglngKigyoCd & " " _
					 & "AND VM_企業仕入先.企業CD = " & aghidKigyoCd & " " _
					 & "ORDER BY VM_企業仕入先.仕入先CD"
		else
			agstrSQL = agstrSQL & "WHERE VM_企業仕入先.企業CD = " & aglngKigyoCd & " "
			if agintTenpoKbn <> 1 then
				agstrSQL = agstrSQL & "AND M_店舗仕入先選択.店舗CD = " & Session("wk_BrcCD") & " "
				agstrSQL = agstrSQL & "ORDER BY M_店舗仕入先選択.優先順位,VM_企業仕入先.仕入先CD"
			else
				agstrSQL = agstrSQL & "ORDER BY VM_企業仕入先.仕入先CD"
			end if
			
		end if
	end if
	if agintJyokenKbn = "2" and aglngTenpoCd = 0 then
		agstrSQL = "SELECT VM_企業仕入先.仕入先CD, VM_企業仕入先.仕入先略称, " _
					 & "ISNULL(M_店舗仕入先選択WK.OB表改ﾍﾟｰｼﾞ有無,1), " _
					 & "ISNULL(M_店舗仕入先選択WK.OB表出力有無,1), " _
					 & "M_店舗仕入先選択WK.店舗CD " _
					 & "FROM VM_企業仕入先 LEFT JOIN  " _
					 & "(SELECT M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.OB表改ﾍﾟｰｼﾞ有無,M_店舗仕入先選択.OB表出力有無" _
					 & " FROM M_店舗仕入先選択" _
					 & " WHERE M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " ) M_店舗仕入先選択WK " _
					 & "ON (M_店舗仕入先選択WK.仕入先CD = VM_企業仕入先.仕入先CD) " _
					 & "AND (M_店舗仕入先選択WK.企業CD = VM_企業仕入先.企業CD) "
		if agintTenpoKbn <> 1 then
			agstrSQL = agstrSQL & " INNER JOIN M_店舗仕入先選択 ON " _
								& " VM_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD " _
		                        & " AND VM_企業仕入先.企業CD = M_店舗仕入先選択.企業CD " 
		end if
		if agintComType = CON_SIIRE then
			agstrSQL = agstrSQL & "WHERE VM_企業仕入先.仕入先CD = " & aglngKigyoCd & " " _
					 & "AND VM_企業仕入先.企業CD = " & aghidKigyoCd & " " _
					 & "ORDER BY VM_企業仕入先.仕入先CD"
		else
			agstrSQL = agstrSQL & "WHERE VM_企業仕入先.企業CD = " & aglngKigyoCd & " "
			if agintTenpoKbn <> 1 then
				agstrSQL = agstrSQL & "AND M_店舗仕入先選択.店舗CD = " & Session("wk_BrcCD") & " "
				agstrSQL = agstrSQL & "ORDER BY M_店舗仕入先選択.優先順位,VM_企業仕入先.仕入先CD"
			else
				agstrSQL = agstrSQL & "ORDER BY VM_企業仕入先.仕入先CD"
			end if
			
		end if
	end if
	if agintJyokenKbn = "2" and aglngTenpoCd <> 0 then
		agstrSQL = "SELECT convert(varchar,M_店舗仕入先選択.仕入先CD), VM_企業仕入先.仕入先略称, " 
		agstrSQL = agstrSQL & " M_店舗仕入先選択.OB表改ﾍﾟｰｼﾞ有無, M_店舗仕入先選択.OB表出力有無,優先順位 " 
		agstrSQL = agstrSQL & " FROM M_店舗仕入先選択 INNER JOIN VM_企業仕入先 " 
		agstrSQL = agstrSQL & " ON (M_店舗仕入先選択.仕入先CD = VM_企業仕入先.仕入先CD) " 
		agstrSQL = agstrSQL & " AND (M_店舗仕入先選択.企業CD = VM_企業仕入先.企業CD) "
		if agintComType = CON_SIIRE then
			agstrSQL = agstrSQL & " WHERE M_店舗仕入先選択.仕入先CD = " & aglngKigyoCd 
			agstrSQL = agstrSQL & " AND M_店舗仕入先選択.企業CD = " & aghidKigyoCd 
			agstrSQL = agstrSQL & " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd 
			agstrSQL = agstrSQL & " ORDER BY M_店舗仕入先選択.優先順位, M_店舗仕入先選択.仕入先CD"
		else
			agstrSQL = agstrSQL & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
			agstrSQL = agstrSQL & " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd  
			agstrSQL = agstrSQL & " UNION SELECT 'h' + convert(varchar,WK_配送.店舗CD),'(配送)'+WK_配送.店舗名称"
			agstrSQL = agstrSQL & ",M_配送店舗設定.OB表改ﾍﾟｰｼﾞ有無, M_配送店舗設定.OB表出力有無,99999"
			agstrSQL = agstrSQL & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_店舗"
			agstrSQL = agstrSQL & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
			agstrSQL = agstrSQL & " ON M_店舗.企業CD=WK_配送.企業CD"
			agstrSQL = agstrSQL & " INNER JOIN M_配送店舗設定"
			agstrSQL = agstrSQL & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
			agstrSQL = agstrSQL & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
			agstrSQL = agstrSQL & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
			agstrSQL = agstrSQL & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
			agstrSQL = agstrSQL & " ORDER BY 5, 1"
		end if
	end if
	'*** 2001/11/21 update end takamatsu ***
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)

	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML("検索データがありません","")
	
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")

	case SQL_NG
	Response.Write agstrSQL
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
	'HTML文作成
	case else
		call asEditHTML
	end select
	
end sub
%>


<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 002
'*  機能概要　: 店舗仕入先選択に出力の有無と改ページの有無を更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/15 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
Dim xSql
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintShuturyoku		'出力
Dim apintKaipage		'改ページ
Dim apintMeisaiCnt		'明細件数


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false
	
	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	objConn.BeginTrans
	
	'明細件数セット
	apintMeisaiCnt = cint(Request("hidMeisaiCnt"))

	for agintI = 0 to apintMeisaiCnt
		'■出力
		if (Request("chkShuturyoku" & agintI)="") then
			apintShuturyoku = 0	'未選択
		else
			apintShuturyoku = 1	'選択
		end if
		
		'■改ページ
		if (Request("chkKaipage" & agintI)="") then
			apintKaipage = 0	'未選択
		else
			apintKaipage = 1	'選択
		end if
		
		'明細データセット（仕入先CD・出力・改ページ）
'		agstrMeisaiData = agstrMeisaiData & right("00000000" & Request("hidShiiresakiCd" & agintI),8) & apintShuturyoku & apintKaipage

		if cint(agintJyokenKbn)=1 then
			xSql = "DELETE M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
			xSql = xSql & " WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ出力.企業CD=" & aglngKigyoCd
			xSql = xSql & " and M_業態ｵｰﾀﾞﾌﾞｯｸ出力.業態CD=" & aglngTenpoCd
			xSql = xSql & " and M_業態ｵｰﾀﾞﾌﾞｯｸ出力.仕入先CD=" & Request("hidShiiresakiCd" & agintI)
		
			objConn.execute xsql
			If Err.number <> 0 Then
					Response.Write xsql
				objConn.RollbackTrans
				call asMsgHTML("データ更新に失敗しました","")
				exit function
			End If

			xSql = "INSERT INTO M_業態ｵｰﾀﾞﾌﾞｯｸ出力 VALUES ("
			xSql = xSql & aglngKigyoCd 
			xSql = xSql & "," & aglngTenpoCd
			xSql = xSql & "," & Request("hidShiiresakiCd" & agintI)
			xSql = xSql & "," & apintKaipage
			xSql = xSql & "," & apintShuturyoku
			xSql = xSql & ",'" & agstrUserId & "'"
			xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"

			objConn.execute xsql
			If Err.number <> 0 Then
					Response.Write xsql
				objConn.RollbackTrans
				call asMsgHTML("データ更新に失敗しました","")
				exit function
			End If
		else
			if clng(aglngTenpoCd)=0 then
				if left(Request("hidShiiresakiCd" & agintI),1)="h" then
				'配送部門
					xSql = "DELETE M_配送店舗設定"
					xSql = xSql & " WHERE M_配送店舗設定.企業CD=" & aglngKigyoCd
					xSql = xSql & " AND M_配送店舗設定.店舗CD=" & aglngTenpoCd
					xSql = xSql & " AND M_配送店舗設定.配送部門CD=" & Mid(Request("hidShiiresakiCd" & agintI),2)
				else
				'仕入先
					xSql = "DELETE M_店舗仕入先選択"
					xSql = xSql & " WHERE M_店舗仕入先選択.企業CD=" & aglngKigyoCd
					xSql = xSql & " AND M_店舗仕入先選択.店舗CD=" & aglngTenpoCd
					xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=" & Request("hidShiiresakiCd" & agintI)
				end if
				
				objConn.execute xsql
				If Err.number <> 0 Then
					objConn.RollbackTrans
					Response.Write xsql
					call asMsgHTML("データ更新に失敗しました","")
					exit function
				End If
					
				if left(Request("hidShiiresakiCd" & agintI),1)="h" then
				'配送部門
					xSql = "INSERT INTO M_配送店舗設定 VALUES ("
					xSql = xSql & aglngKigyoCd 
					xSql = xSql & "," & aglngTenpoCd
					xSql = xSql & "," & Mid(Request("hidShiiresakiCd" & agintI),2)
					xSql = xSql & "," & apintKaipage
					xSql = xSql & "," & apintShuturyoku
					xSql = xSql & ",'" & agstrUserId & "'"
					xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				else
				'仕入先
					xSql = "INSERT INTO M_店舗仕入先選択	VALUES ("
					xSql = xSql & aglngKigyoCd 
					xSql = xSql & "," & aglngTenpoCd
					xSql = xSql & "," & Request("hidShiiresakiCd" & agintI)
					xSql = xSql & ",99"
					xSql = xSql & "," & apintKaipage
					xSql = xSql & "," & apintShuturyoku
					xSql = xSql & ",'" & agstrUserId & "'"
					xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				end if

				objConn.execute xsql
				If Err.number <> 0 Then
					Response.Write xsql
					objConn.RollbackTrans
					call asMsgHTML("データ更新に失敗しました","")
					exit function
				End If
			else
				if left(Request("hidShiiresakiCd" & agintI),1)="h" then
				'配送部門
					xSql = "UPDATE M_配送店舗設定 SET"
					xSql = xSql & " OB表改ﾍﾟｰｼﾞ有無=" & apintKaipage
					xSql = xSql & ",OB表出力有無	=" & apintShuturyoku
					xSql = xSql & ",ﾕｰｻﾞID='" & agstrUserId & "'"
					xSql = xSql & ",更新日付='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
					xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
					xSql = xSql & " AND 店舗CD=" & aglngTenpoCd
					xSql = xSql & " AND 配送部門CD=" & Mid(Request("hidShiiresakiCd" & agintI),2)
				else
				'仕入先
					xSql = "UPDATE M_店舗仕入先選択 SET"
					xSql = xSql & " OB表改ﾍﾟｰｼﾞ有無=" & apintKaipage
					xSql = xSql & ",OB表出力有無	=" & apintShuturyoku
					xSql = xSql & ",M_店舗仕入先選択.ﾕｰｻﾞID='" & agstrUserId & "'"
					xSql = xSql & ",M_店舗仕入先選択.更新日付='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
					xSql = xSql & " WHERE M_店舗仕入先選択.企業CD=" & aglngKigyoCd
					xSql = xSql & " AND M_店舗仕入先選択.店舗CD=" & aglngTenpoCd
					xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=" & Request("hidShiiresakiCd" & agintI)
				end if

				objConn.execute xsql
				If Err.number <> 0 Then
					Response.Write xsql
					objConn.RollbackTrans
					call asMsgHTML("データ更新に失敗しました","")
					exit function
				End If
			end if
		end if
	next

	objConn.CommitTrans

	'業態ｵｰﾀﾞｰﾌﾞｯｸ更新処理
'	With apobjCommand
		'ｺﾈｸﾄ
'		Set .ActiveConnection = objConn
		'TimeOut時間の設定
'		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
'		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸ作成更新"
		'ﾊﾟﾗﾒｰﾀ設定
'		if agintComType = CON_SIIRE then '【仕入先】
'			.Parameters.Append .CreateParameter("KigyouCd",3,1,,aghidKigyoCd)		'企業CD
'		else
'			.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)		'企業CD
'		end if
'		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD(業態CD)
'		.Parameters.Append .CreateParameter("MeisaiData",200,1,450,agstrMeisaiData)	'明細データ
'		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,apintMeisaiCnt+1)		'明細カウント
'		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)			'ﾕｰｻﾞｰID
'		.Parameters.Append .CreateParameter("JyokenKbn",3,1,,agintJyokenKbn)		'検索条件
'		Err.number = 0
		

		'実行
'		.Execute
'		If Err.number <> 0 Then
'			call asMsgHTML("データ更新に失敗しました","")
'			exit function
'		End If
		
		
'	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
'	Set apobjCommand = Nothing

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
	<BODY onload="CommandRedrawNone();">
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

