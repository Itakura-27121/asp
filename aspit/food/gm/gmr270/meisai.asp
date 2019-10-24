<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: オーダブック作成の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  　　　　		 : 2004/03/03 Ver 003 食材コード表示機能追加対応  by toho大森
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


//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	//データなし、エラー時はOnLoad処理を行わない
	if (document.frmMeisai.OnLoadFlg.value==1){
		//検索時のコード出力区分が2(業者食材コード)の場合は仕入先プレビューのみ使用可 → 追加
		if (document.frmMeisai.hidCodePrn.value==2){
			parent.fraCommand.location.href="command.asp?hidCommandPhase=3&hidPhase=<%=Request("hidPhase")%>&hidCodePrn=<%=Request("hidCodePrn")%>";}
		else{
			parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidPhase=<%=Request("hidPhase")%>&hidCodePrn=<%=Request("hidCodePrn")%>";}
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

Dim agintTenpoKbn

Dim agstrPrcID          'プログラムID

Dim agKigyo				'企業CDCSV
Dim agTenpoCd			'業態or店舗CDCSV

Dim agTenpoCdLoop()		'業態or店舗CD

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim agstrAllKigyoTenpoCd		'全抽出店舗or業態データ
Dim agstrAllKigyoTenpoCnt       '全抽出店舗or業態データ件数

	'メイン
	call Main
	
	'データベース接続解除
	call cfCloseDatabase
	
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

	'DB接続
	call cfConnectDatabase
	
	'プログラムID
	agstrPrcID = Right(Session("PROCID"),1)
	
	select case agstrPrcID
	case "0"			'通常
		agintTenpoKbn	= Request("hidTenpoKbn")		'店舗区分
		aglngKigyoCd = Request("hidKigyoCd")			'企業コード
	case "1"			'ｼﾞｰ
		agintTenpoKbn	= Request("hidTenpoKbn")		'店舗区分
		aglngKigyoCd = Request("selKigyoList")			'企業コード
	case "2"			'ｻﾞｰ
		agintTenpoKbn	= Request("hidTenpoKbn")		'店舗区分
		aglngKigyoCd = Request("selKigyoList")			'企業コード
	case "3"			'SVR
		agintTenpoKbn	= 1								'店舗区分
		aglngKigyoCd = left(Request("selTenpoList"),8)			'企業コード
	end select
	
	aglngTenpoCd = Request("selTenpoList")			'店舗コード
	agstrUserId  = Request("hidUserId")				'ﾕｰｻﾞｰID
	
	agintHyojiKensu = Request("selKensu")			'表示件数
	agintKensakuHoko = Request("hidKensakuHoukou")	'検索方向
	agintRcdNum		= cint(Request("hidRcdNumber"))	'レコードナンバー

	'*** 2001/11/21 add start takamatsu ***
	agintJyokenKbn = Request("hidJyokenKbn")		'検索条件
	agintComType = cstr(Session("wk_ComType"))		'利用者区分
	if agintComType = CON_SIIRE then '【仕入先】
		aghidKigyoCd = Request("selKigyoList")		'企業コード
	end if
	'*** 2001/11/21 add end takamatsu ***
	
'	if Request("rdoJyoken") = 1 then
		'全店舗
'		agstrAllKigyoTenpoCd = Split(CStr(Request("hidKigyoTenpoCd")),",")
'	else
		'全業態
'		agstrAllKigyoTenpoCd = Split(CStr(Request("hidKigyoGyotaiCd")),",")
'	end if
	
'	if aglngTenpoCd = 0 then
'		agstrAllKigyoTenpoCnt = UBound(agstrAllKigyoTenpoCd)
'	else
'		agstrAllKigyoTenpoCnt = 1
'	end if
	
	'処理対象企業CD、店舗or業態の設定
'	Call afSetOutputKigyoTenpo

	'CSV作成処理
'	select case agstrPrcID
'	case "0"			'通常
'		aglngKigyoCd = Request("hidKigyoCd")			'企業コード
'		agKigyo = aglngKigyoCd
		
'		aglngTenpoCd = Request("selTenpoList")			'店舗コード
'		agTenpoCd = aglngTenpoCd
'	case "1","2","3"	'ｼﾞｰ、ｻﾞｰ、SVR
'		If agstrPrcID <> 3 Then
'			If InStr(Request("selTenpoList") , "NOSELECT") <> 0 Then
'				'企業選択なしの場合
'				agKigyo = Request("hidKigyoCd")		'企業コードCSV
'			Else
'				'企業選択ありの場合
'				agKigyo = request("selTenpoList")
'			End If
'		Else
'			'企業コードCSV格納
'			agKigyo = Request("hidKigyoCd")			'企業コードCSV
'		End If
'
'		'業態or店舗CSV格納
'		if agintJyokenKbn = 1 then
'			'業態
'			If Request("selTenpoList") = 0 Then
'				'店舗選択なしの場合
'				agTenpoCd = request("hidGyotaiCd")
'				agTenpoCd = request("hidKigyoGyotaiCd")
'			Else
'				'店舗選択ありの場合
'				agTenpoCd = request("selTenpoList")
'			End If
'		else
'			'店舗
'			If Request("selTenpoList") = 0 Then
'				'店舗選択なしの場合
''				agTenpoCd = request("hidTenpoCd")
'				agTenpoCd = request("hidKigyoTenpoCd")
'			Else
'				'店舗選択ありの場合
'				agTenpoCd = request("selTenpoList")
'			End If
'		end if
'	end select
			
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData
'		call asEditHTML

	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if not (afUpdate()) then exit sub
		'②明細表示
		call afGetData
'		call asEditHTML
			
	'◆仕入先プレビューボタン押下時
	case "2"
		'①データ更新
		if not (afUpdate()) then exit sub
		'②明細表示
		agintKensakuHoko = 1
		agintRcdNum = agintRcdNum - cint(agintHyojiKensu)
		call afGetData
'		call asEditHTML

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

	'HTML作成
	%>
	
<% if (Request("hidUpFlg")="2") then %>	
	<BODY OnLoad="parent.fraKensaku.document.frmKensaku.submit();">
<% else %>	
	<BODY OnLoad="CommandRedrawOK();if(document.frmMeisai.OnLoadFlg.value==1){frmMeisai.chkShuturyoku0.focus();}">
<% end if %>

	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE  width=500 ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>

<% 
'		if afGetData = false then
%>
<!--			<input type="hidden" name="OnLoadFlg" value="<%=0%>">
		</TR>
	</TABLE>
	</form>
	</CENTER>
	
	</BODY>
	

	</HTML>
-->
<% 
'			exit sub
'		end if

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
							onclick="frmMeisai.hidUpFlg.value=1;" checked>
					<%	end if %>
				</TD>
				<!--改ページの有無-->
				<TD width=100px height=10px align=center>
					<%	if (agvalTblData(2,agintI)="0") then %>
							<INPUT name="chkKaipage<%=agintI%>" type=checkbox value=1 
								onclick="frmMeisai.hidUpFlg.value=1;">
					<%	else %>
							<INPUT name="chkKaipage<%=agintI%>" type=checkbox value=1 
								onclick="frmMeisai.hidUpFlg.value=1;" checked>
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
	<% if agintComType = CON_SIIRE then %>
		<INPUT type="hidden" name="selKigyoList" value=<%= aghidKigyoCd %>>				<!--企業CD-->
	<% else%>
		<INPUT type="hidden" name="selKigyoList" value=<%= aglngKigyoCd %>>				<!--企業CD-->
	<% end if %>
	<input type="hidden" name="selHacchu" value="<%=request("selHacchu")%>">
	<input type="hidden" name="rdoSize" value="<%=request("rdoSize")%>">
	<input type="hidden" name="selTitleList" value="<%=request("selTitleList")%>">
	<%
	for agintI=0 to ubound(agvalTblData,2)
	%>
		<INPUT type="hidden" name="hidShiiresakiCd<%=agintI%>" value=<% = agvalTblData(0,agintI) %>>	<!--仕入先CD-->
	<%
	next
	%>
	<input type="hidden" name="hidTenpoKbn" value="<%=request("hidTenpoKbn")%>">

	<%'検索押下時のコード出力区分 → 追加%>
	<INPUT type="hidden" name="hidCodePrn" value="<%=Request("hidCodePrn")%>">

	<INPUT type="hidden" name="hidKigyoCSV" value="<%=Replace(CStr(Request("hidKigyoCd")), " ", "")%>">
	<INPUT type="hidden" name="hidTenpoCSV" value="<%=Replace(CStr(Request("selTenpoList")), " ", "")%>">
	<input type="hidden" name="OnLoadFlg" value="<%=1%>">
	</form>
	</CENTER>
	
	</BODY>
	

	</HTML>
	
<%
end sub
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False
	
	if Right(Session("PROCID"), 1) = 0 then
		'企業CD
		xstrReqSelKigyoCSV = Replace(CStr(Request("hidKigyoCd")), " ", "")
		aglngKigyoCd = xstrReqSelKigyoCSV
	else
		'企業CD
		xstrReqSelKigyoCSV = Replace(CStr(Request("selTenpoList")), " ", "")
		aglngKigyoCd = xstrReqSelKigyoCSV
	end if
	
	'店舗or業態CD
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpoList")), " ", "")
	aglngTenpoCd = xstrReqSelTenpoCSV
	
'	if xstrReqSelTenpoCSV = 0 then		'店舗ﾛｸﾞｲﾝ時
	if agintTenpoKbn <> 1 then
		'店舗
		xstrReqSelTenpoCSV = Session("wk_BrcCD")	
	end if
	
	'店舗or業態CDが選択なしの場合
	if aglngTenpoCd <> 0 then
		'業態
		if agintJyokenKbn = 1 then
		
			'店舗選択無しの場合、全店舗分のCSV文字列を取得する
			If xstrReqSelTenpoCSV = 0 Then
				apblnFlgTenpoNoSelect  = True
				If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", false) Then
					Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(meisai.asp):店舗CSV取得ｴﾗｰ", "Error", "gmr270")
					call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
					Exit Function
				End If
			Else
				apblnFlgTenpoNoSelect    = False
				
				apblnFlgTenpoMultiSelect = (InStr(xstrReqSelTenpoCSV, ",") <> 0)
			'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
				xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
			End If
			
			'表示対象企業・業態取得
			xSql = ""
			xSql = xSql & "SELECT M_企業.企業CD"
			xSql = xSql & "     , M_業態.業態CD"
			xSql = xSql & "  FROM M_企業"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_業態"
			xSql = xSql & "    ON M_企業.企業CD = M_業態.企業CD"
			xSql = xSql & " WHERE 1 = 1"
			Select Case Right(Session("PROCID"), 1)
				Case "0"	'★通常機能
					xSql = xSql & "  AND M_業態.企業CD = " & xstrReqSelKigyoCSV
					xSql = xSql & "  AND M_業態.業態CD IN (" & xstrReqSelTenpoCSV & ")"
				Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
					If xstrReqSelKigyoCSV <> "0" Then
						'企業選択が有る場合
						xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
					End If
					xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態.企業CD) ,8)"
					xSql = xSql & "                       + Right('000' + Convert(Varchar, M_業態.業態CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
				Case "3"	'★SVR機能
					xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態.企業CD) ,8)"
					xSql = xSql & "                       + Right('000' + Convert(Varchar, M_業態.業態CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
			End Select
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       M_企業.企業CD"
		else
				
			'表示対象企業・店舗取得
			xSql = ""
			xSql = xSql & "SELECT M_企業.企業CD"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "  FROM M_企業"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
			xSql = xSql & " WHERE 1 = 1"
			Select Case Right(Session("PROCID"), 1)
				Case "0"	'★通常機能
					xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
					xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
				Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
					If xstrReqSelKigyoCSV <> "0" Then
						'企業選択が有る場合
						xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
					End If
					xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
					xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
				Case "3"	'★SVR機能
					xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
					xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
			End Select
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       M_企業.企業CD"	
		end if
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, false)	
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gmr270")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintErrCd = 0
				Exit Function
		End Select
		
		'取得データを企業別に分類しながら配列にセット
		apintKigyoCdLoopCnt = 0
		For xIdx = 0 To (xintTempCnt - 1)
			If xIdx = 0 Then
				'初回時、データセット
				Redim aparrKigyoLoopDataTbl(0)
				Redim aparrTenpoCSVLoopDataTbl(0)
				apintKigyoCdLoopCnt = 1
				aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
				aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
			Else
				'２回目以降、企業ブレイクを監視
				If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
					'企業か業態のブレイク時、新たな配列を確保
					Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
					Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
					aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
					aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
					apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
				Else
					'同一企業の場合、店舗CDを追加
					aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
				End If
			End If
		Next
	else
		apintKigyoCdLoopCnt = 1
		
		Redim aparrKigyoLoopDataTbl(0)
		Redim aparrTenpoCSVLoopDataTbl(0)
		'企業CD
		aparrKigyoLoopDataTbl(0)    = Trim(CStr(aglngKigyoCd))
		'業態or店舗
		aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(aglngTenpoCd))
	end if
		
	afSetOutputKigyoTenpo = True
End Function
%>


<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 002
'*  機能概要　: M_店舗仕入先選択・VM_企業仕入先よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2005/06/15 Ver 003 配送部門対応  by 山村
'*          　: 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql
Dim xKigyo
Dim xIdx
dim xstrKigyoCd

	afGetData = false
	
	'検索開始レコード位置設定 
	agintRcdCnt = 0
		
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
'	For xIdx = 0 To agstrAllKigyoTenpoCnt - 1
	
		'通常以外で、業態or店舗指定なし
'		if agstrPrcID <> 0 and aglngTenpoCd = 0 then
'			xKigyo = CStr(Request("hidAllKigyoCd"))
'			apstrTenpoCdCSVLoop = 0
'		else
	
			'処理対象企業CD、店舗or業態CDのセット
			if agintComType = CON_SIIRE then
				xKigyo=aghidKigyoCd
			else
				xKigyo=aglngKigyoCd
			end if
			apstrTenpoCdCSVLoop = clng(right(aglngTenpoCd,4))
'		end if
				
		
		'*** 2001/11/21 update start takamatsu ***
		if agintJyokenKbn = "1" then
		'業態OB or 店舗指定なし店舗OB
			xSql = "SELECT VM_企業仕入先.仕入先CD, VM_企業仕入先.仕入先略称" 
			xSql = xSql & ",ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表改ﾍﾟｰｼﾞ有無,1)" 
			xSql = xSql & ",ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表出力有無,1)" 
			xSql = xSql & "," & apstrTenpoCdCSVLoop 
			xSql = xSql & " FROM VM_企業仕入先 LEFT JOIN  " 
			xSql = xSql & " (SELECT * FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 WHERE 企業CD in(" & xKigyo & ") AND M_業態ｵｰﾀﾞﾌﾞｯｸ出力.業態CD = " & apstrTenpoCdCSVLoop & " ) M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK " 
			xSql = xSql & " ON M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.仕入先CD=VM_企業仕入先.仕入先CD" 
			xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.企業CD=VM_企業仕入先.企業CD"
			if agintTenpoKbn <> 1 then
			'店舗起動
				xSql = xSql & " INNER JOIN M_店舗仕入先選択 ON " 
				xSql = xSql & " VM_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD " 
			    xSql = xSql & " AND VM_企業仕入先.企業CD = M_店舗仕入先選択.企業CD " 
			end if
			if agintComType = CON_SIIRE then
			'仕入先起動
				xSql = xSql & " WHERE VM_企業仕入先.仕入先CD =" & aglngKigyoCd
				xSql = xSql & " AND VM_企業仕入先.企業CD =" & xKigyo
				xSql = xSql & " ORDER BY VM_企業仕入先.仕入先CD"
			else
				xSql = xSql & " WHERE VM_企業仕入先.企業CD in(" & xKigyo & ")"
				if agintTenpoKbn <> 1 then
				'店舗起動
					xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & Session("Wk_BrcCd") & " "
					xSql = xSql & " ORDER BY M_店舗仕入先選択.優先順位,VM_企業仕入先.仕入先CD"
				else
				'本部起動
					xSql = xSql & " ORDER BY 1"
				end if
					
			end if
		else
		'店舗OB
			xSql = "SELECT VM_企業仕入先.仕入先CD, VM_企業仕入先.仕入先略称, " 
			xSql = xSql & " M_店舗仕入先選択.OB表改ﾍﾟｰｼﾞ有無, M_店舗仕入先選択.OB表出力有無 "
			xSql = xSql & " FROM VM_企業仕入先"
			if Request("selTenpoList") = 0 then
				xSql = xSql & " LEFT JOIN"
			else
				xSql = xSql & " INNER JOIN"
			end if
			xSql = xSql & " (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & apstrTenpoCdCSVLoop & ") M_店舗仕入先選択"
			xSql = xSql & " ON VM_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD " 
			xSql = xSql & " AND VM_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
			if agintComType = CON_SIIRE then
			'仕入先起動
				xSql = xSql & " WHERE VM_企業仕入先.仕入先CD =" & aglngKigyoCd
				xSql = xSql & " AND VM_企業仕入先.企業CD =" & xKigyo
	'			xSql = xSql & " ORDER BY M_店舗仕入先選択.優先順位,VM_企業仕入先.仕入先CD"
			else
			'
				xSql = xSql & " WHERE VM_企業仕入先.企業CD in(" & xKigyo & ")"
				if Request("selTenpoList") = 0 then		
					xSql = xSql & " UNION SELECT 100000000+WK_配送.店舗CD,'(配送)'+WK_配送.店舗名称"
					xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
					xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"  
					xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
					xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & apstrTenpoCdCSVLoop & ") WK_OB出力"
					xSql = xSql & " ON WK_配送.企業CD=WK_OB出力.企業CD"
					xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
					xSql = xSql & " WHERE IsNull(WK_配送.店舗CD,0)<>0"
				else
					xSql = xSql & " AND M_店舗仕入先選択.店舗CD =" & apstrTenpoCdCSVLoop
					xSql = xSql & " UNION SELECT 100000000+WK_配送.店舗CD,'(配送)'+WK_配送.店舗名称"
					xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
					xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
					xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & apstrTenpoCdCSVLoop & " AND 店舗区分<>2) M_店舗"
					xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
					xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
					xSql = xSql & " INNER JOIN M_配送店舗設定"
					xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
					xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
					xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
					xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & apstrTenpoCdCSVLoop & ") WK_OB出力"
					xSql = xSql & " ON M_店舗.企業CD=WK_OB出力.企業CD"
					xSql = xSql & " AND M_店舗.店舗CD=WK_OB出力.店舗CD"
					xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
					xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
					xSql = xSql & " UNION SELECT 100000000+WK_配送食材.配送部門CD,'(配送)'+WK_配送.店舗名称"
					xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
					xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
					xSql = xSql & " FROM (SELECT 企業CD,配送部門CD FROM M_企業食材 WHERE 企業CD in(" & xKigyo & ") AND 配送部門CD<>0 AND 配送部門CD<>" & apstrTenpoCdCSVLoop
					xSql = xSql & "       GROUP BY 企業CD,配送部門CD) WK_配送食材"
					xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD=" & apstrTenpoCdCSVLoop & " AND 店舗区分<>2) WK_店舗"
					xSql = xSql & " ON WK_配送食材.企業CD=WK_店舗.企業CD"
					xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
					xSql = xSql & " ON WK_配送食材.企業CD=WK_配送.企業CD"
					xSql = xSql & " AND WK_配送食材.配送部門CD=WK_配送.店舗CD"
					xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD=" & apstrTenpoCdCSVLoop & ") WK_OB出力"
					xSql = xSql & " ON WK_店舗.企業CD=WK_OB出力.企業CD"
					xSql = xSql & " AND WK_店舗.店舗CD=WK_OB出力.店舗CD"
					xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
					xSql = xSql & " WHERE IsNull(WK_配送.店舗CD,0)<>0"
				end if
			'	xSql = xSql  & "ORDER BY M_店舗仕入先選択.優先順位, M_店舗仕入先選択.仕入先CD"
			end if
		end if
		'*** 2001/11/21 update end takamatsu ***

		'検索データの取得
		'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
		agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)

		select case agintResultFlg
		'データ無し処理
		case SQL_DATA_NONE
			call asMsgHTML("検索データがありません","")
			exit function
		'他ユーザからのデータ削除時の処理
		case SQL_DATA_DEL
			call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")
			exit function

		case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
			call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
			exit function
		'HTML文作成
		case else
			call asEditHTML
		end select

'	Next
	'△△△△ 企業毎ループここまで △△△△
		
	afGetData = true
	
end function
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
'*  　　　　　: 2005/06/15 Ver 003 ストアドを使用しないように変更、配送部門対応  by 山村
'*          　: 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql
Dim xIdx
Dim xKigyo 
Dim xIdy

'Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintShuturyoku		'出力
Dim apintKaipage		'改ページ
Dim apintMeisaiCnt		'明細件数


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
	
	afUpdate=false
	

	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")

	objconn.BeginTrans
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
'	For xIdy = 0 To agstrAllKigyoTenpoCnt - 1

		'明細件数セット
		apintMeisaiCnt = cint(Request("hidMeisaiCnt"))

		'処理対象企業CD、店舗or業態CDのセット
		
		if agintComType = CON_SIIRE then '【仕入先】
			xKigyo=aghidKigyoCd
		else
			xKigyo=aglngKigyoCd
		end if
		apstrTenpoCdCSVLoop = clng(right(aglngTenpoCd,4))
		
	
		for xIdx = 0 to apintMeisaiCnt
			'■出力
			if (Request("chkShuturyoku" & xIdx)="") then
				apintShuturyoku = 0	'未選択
			else
				apintShuturyoku = 1	'選択
			end if
			
			'■改ページ
			if (Request("chkKaipage" & xIdx)="") then
				apintKaipage = 0	'未選択
			else
				apintKaipage = 1	'選択
			end if
			
			if cint(agintJyokenKbn)=1 then
			'業態OB
				xSql = "DELETE FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
				xSql = xSql & " WHERE 企業CD=" & xKigyo & " AND 業態CD =" & apstrTenpoCdCSVLoop
				xSql = xSql & "   AND 仕入先CD=" & Request("hidShiiresakiCd" & xIdx)
					
				objconn.execute xSql
				If Err.number <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
					call asMsgHTML("データ更新に失敗しました","")
					exit function
				End If

				xSql = "INSERT INTO M_業態ｵｰﾀﾞﾌﾞｯｸ出力 (企業CD,業態CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
				xSql = xSql & " VALUES"
				xSql = xSql & " (" & xKigyo
				xSql = xSql & "," & apstrTenpoCdCSVLoop
				xSql = xSql & "," & Request("hidShiiresakiCd" & xIdx)
				xSql = xSql & "," & apintKaipage
				xSql = xSql & "," & apintShuturyoku
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
					
				objconn.execute xSql		
				If Err.number <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
					call asMsgHTML("データ更新に失敗しました","")
					exit function
				End If
			else
			'店舗OB
				if ccur(Request("hidShiiresakiCd" & xIdx))>100000000 then
				'配送部門
					xSql = "DELETE FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定"
					xSql = xSql & " WHERE 企業CD=" & xKigyo & " AND 店舗CD=" & apstrTenpoCdCSVLoop
					xSql = xSql & "   AND 配送部門CD=" & ccur(right(Request("hidShiiresakiCd" & xIdx),7))
					
					objconn.execute xSql
					If Err.number <> 0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
						call asMsgHTML("データ更新に失敗しました","")
						exit function
					End If
					
					xSql = "INSERT INTO M_配送ｵｰﾀﾞﾌﾞｯｸ指定 (企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
					xSql = xSql & " VALUES"
					xSql = xSql & " (" & xKigyo
					xSql = xSql & "," & apstrTenpoCdCSVLoop
					xSql = xSql & "," & ccur(right(Request("hidShiiresakiCd" & xIdx),7))
					xSql = xSql & "," & apintKaipage
					xSql = xSql & "," & apintShuturyoku
					xSql = xSql & ",'" & Session("LogonID") & "'"
					xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
					
					objconn.execute xSql
					If Err.number <> 0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
						call asMsgHTML("データ更新に失敗しました","")
						exit function
					End If
				else
				'仕入先
					if ccur(aglngTenpoCd)=0 then
						xSql = "DELETE FROM M_店舗仕入先選択"
						xSql = xSql & " WHERE 企業CD=" & xKigyo & " AND 店舗CD=" & aglngTenpoCd
						xSql = xSql & "   AND 仕入先CD=" & Request("hidShiiresakiCd" & xIdx)
					
						objconn.execute xSql
						If Err.number <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
							call asMsgHTML("データ更新に失敗しました","")
							exit function
						End If

						xSql = "INSERT INTO M_店舗仕入先選択 (企業CD,店舗CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
						xSql = xSql & " VALUES"
						xSql = xSql & " (" & xKigyo
						xSql = xSql & "," & aglngTenpoCd
						xSql = xSql & "," & Request("hidShiiresakiCd" & xIdx)
						xSql = xSql & "," & apintKaipage
						xSql = xSql & "," & apintShuturyoku
						xSql = xSql & ",'" & Session("LogonID") & "'"
						xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
					
						objconn.execute xSql
						If Err.number <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
							call asMsgHTML("データ更新に失敗しました","")
							exit function
						End If
					else
									
						xSql = "UPDATE M_店舗仕入先選択 SET "
						xSql = xSql & " OB表改ﾍﾟｰｼﾞ有無=" & apintKaipage
						xSql = xSql & ",OB表出力有無=" & apintShuturyoku
						xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
						xSql = xSql & ",更新日付='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
						xSql = xSql & " WHERE 企業CD=" & xKigyo & " AND 店舗CD=" & aglngTenpoCd
						xSql = xSql & "   AND 仕入先CD=" & Request("hidShiiresakiCd" & xIdx)
					
						objconn.execute xSql
						If Err.number <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
							call asMsgHTML("データ更新に失敗しました","")
							exit function
						End If

					end if
				end if 
			end if
			
			'明細データセット（仕入先CD・出力・改ページ）
		'	agstrMeisaiData = agstrMeisaiData & right("00000000" & Request("hidShiiresakiCd" & agintI),8) & apintShuturyoku & apintKaipage
		next

'	next
	
	objconn.CommitTrans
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

