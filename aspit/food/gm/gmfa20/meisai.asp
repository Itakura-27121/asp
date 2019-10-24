<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : オーダブックマスタ(業態)の明細画面を作成
'*  備考        :
'*  更新履歴    : 2004/01/14 Ver 001 版数を001とする  by 井上
'*              : Rev 11.12.19 終了食材背景グレー表示処理追加 by 田坂
'*              : Rev 11.12.19 食材コード表示追加、終了食材背景グレー表示処理追加 by 田坂
'*              : Rev 13.5.15  全選択・全選択解除追加対応 by 佐藤
'*              : Rev 13.6.29  使用食材選択マスタの設定が反映されていない不具合を修正 by 田坂
'*              : Rev 13.7.5   店舗仕入先選択マスタの設定が反映されていない不具合を修正 by 田坂
'*              : Rev 13.8.2   半製品選択時、検索結果無しになる不具合を修正 by 田坂
'*              : Rev 13.8.29  上記対応で企業食材マスタありきになってしまった不具合を修正 by 土井
'*              : Rev 14.7.29  発注分類名称指定検索時にエラーとなるバグ修正 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script type="text/javascript">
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

function afUpdateMsg1()
{
	// ---- del-sta (Rev 9.11.25) by y.ikematsu ----
	//frmMeisai.hidUpFlg.value=2;
	//parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;
	//frmMeisai.submit();	
	// ---- del-end (Rev 9.11.25) by y.ikematsu ----	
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
//2013.05.15 upd sato
//	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidFromGMF210=<%=Request("hidFromGMF210")%>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
//2013.05.15 upd sato
	//parent.fraCommand.location.href="command.asp";
	parent.fraCommand.location.href="command.asp?hidFromGMF210=<%=Request("hidFromGMF210")%>";
}

//明細の全選択・全選択解除処理
function afSetMeisaiCheck(pFlg)
{

	if (Number(document.frmMeisai.hidMeisaiCnt.value) != 0) {
		if (Number(document.frmMeisai.hidMeisaiCnt.value) == 1) {
			document.frmMeisai.chkSentaku0.checked = pFlg;
		}else{
			for (jIdx = 0; jIdx < Number(document.frmMeisai.hidMeisaiCnt.value); jIdx++){
				document.frmMeisai.chkSentaku[jIdx].checked = pFlg;
			}
		}
	
		frmMeisai.hidUpFlg.value=1;
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;
	
	}

}

-->
</script>
</head>

<%

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agstrSQL			'SQL文
Dim agstrWhere			'Where句
Dim	agstrJoin			'Join句
Dim	agstrOrder			'Order句
Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ
Dim aglngKigyoCd		'企業CD
Dim agstrUserId			'ﾕｰｻﾞｰID
Dim agintHyojiKensu		'表示件数
Dim agstrHacchuDataTbl()	'発注分類保存配列
Dim agintHacchuDataCnt		'発注分類保存配列・件数
Dim agintShokuzaiCD		'食材CD
Dim agintHachuNM		'発注分類名
Dim agintPhase			'フェイズ（0:検索 2:選択分 3:全件 5：未選択）
Dim agstrGyotaiCd		'選択：業態CD
Dim agstrTenpoCd		'選択：店舗CD
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agintTenpoKbn		'店舗区分
Dim	agintKidou			'起動元判断フラグ (0:企業 1:仕入先)
Dim agintJyouken		'検索条件 (0:店舗 1:業態)
Dim agintSortJyun		'ソート順 (0:業態 1:地区 2:店舗)
Dim agstrTaisyoDate		'対象日付(新規登録日)
Dim agstrEndDate		'取扱終了日
Dim agintBtnAllFlg		'全件ボタンフラグ	
Dim agintError			'エラー処理コード

Dim agstrDateG_F        '決算月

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
'*  更新履歴　　　: 2004/01/14 Ver 001 版数を001とする  by 井上
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'--------------------------追加変更 2001/11/19 miyagi --------------------------
	
	agintKidou = request("hidKidou")							'起動元判断フラグ
	agintJyouken = request("rdoJyouken")						'検索条件(業態 or 店舗)
	agintSortJyun = request("SortJyun")							'ソート順(1:業態 2:地区 3:店舗)
	agintTenpoKbn = Request("hidTenpoKbn")						'店舗区分
	'aglngKigyoCd = Request("hidKigyoCd")						'企業コード
	if	agintJyouken	=	0 then
		agstrTenpoCd = replace(Request("selTenpoList"),", ",",")	'店舗選択
	else
		agstrGyotaiCd = replace(Request("selGyotaiList"),", ",",")	'業態選択
	end if
	'---------------------------------- end -------------------------------------
	
' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
	if agintKidou = 1 then										'--仕入先起動--
		aglngKigyoCd = request("selKigyoList")					'企業CD
		agintTenpoKbn = 0
	else														'--企業起動--
		agintTenpoKbn = Request("hidTenpoKbn")					'店舗区分
		aglngKigyoCd = Request("hidKigyoCd")					'企業コード
	end if
' ---- add-end (Rev 9.11.25) by y.ikematsu ----
	
	
	agintShokuzaiCD  = trim(Request("hidShokuzaiCD"))			'食材CD

	agintHachuNM  =  trim(Request("txtHachuNM"))				'発注分類名
	agstrUserId  = Request("hidUserId")							'ﾕｰｻﾞｰID
	agintHyojiKensu = Request("selKensu")						'表示件数	
	agintKensakuHoko = Request("hidKensakuHoukou")				'検索方向
	agintPhase		= Request("hidPhase")						'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		= cint(Request("hidRcdNumber"))				
	agstrSessionID	= Request("hidSessionID")					'セッションID
	agstrSysDate	= Request("hidSysDate")						'作成日付
	agintBtnAllFlg  = Request("hidBtnAllFlg")					'全件ボタンフラグ
	
	
	if Request("hidFirstFlg") = "0" then
		if not (afCreateWkData()) then 	exit sub
		agintBtnAllFlg  = Request("hidPhase")					'全件ボタンフラグ
	end if
	
	'if	Request("txtHachuNM") = ""	then	
	'	agintHachuNM  = "%" & trim(Request("txtHachuNM")) & "%"
	''end	if
	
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
'*  更新履歴　: 2004/01/14 Ver 001 版数を001とする  by 井上
'*  更新履歴　: Rev 11.12.19 終了食材背景グレー表示処理追加 by 田坂
'*			  : Rev 13.5.15 全選択・全選択解除ボタン追加 by 佐藤
'************************************************************************
Dim xstrSystemDate		'システム年月日
dim i
Dim xIdx
Dim xstrShokuzaiExpire
Dim xBackColor          '背景色

	If Left(Trim(agstrEndDate),4) = "9999" Then
		xstrShokuzaiExpire = "　"
	Else
		xstrSystemDate = Format(now,"yyyy/mm/dd")
		If agstrEndDate < xstrSystemDate Then
			xstrShokuzaiExpire = "<font color=""red""><strong>取扱終了日：" & agstrEndDate & "</strong></font>"
		Else
			xstrShokuzaiExpire = "<font color=""black"">取扱終了日：" & agstrEndDate & "</font>"
		End If
	End If

	'HTML作成
	%>
	<body OnLoad="CommandRedrawOK();afmeisyo(<%=agintJyouken%>)">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

	<!--ボタン・件数部-->
	<table width="890" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<% if (Left(Trim(agstrEndDate),4) <> "9999") then %>
		<tr>
			<td width="28%" align="right">
				<!--取扱終了日のメッセージ-->
				<% =xstrShokuzaiExpire %>
			</td>
			<td width="44%" colspan="2">
			</td>
		</tr>
	<% end if %>
		<tr>
			<td width="28%" align="right">
				<!--全選択・全選択解除-->
				<input type="button" name="btnSentakuAll" value="全選択" style="width: 75px" onclick="afSetMeisaiCheck(true);">
				<input type="button" name="btnSentakuKaijo" value="全選択解除" style="width: 85px" onclick="afSetMeisaiCheck(false);">
			</td>
			<td width="44%" align="center">

<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr><td width="25%"><label style="WIDTH: 75px" width="75"></label></td>
					<td width="50%">
						<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
								
								<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<font color="white">件数：</font>
									<font color="white"><strong><% = agintRcdCnt %></strong></font>
									<font color="white">件（</font>
									<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
										<%for xIdx=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
												if xIdx = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
													%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
												else
													%><option value="<%=xIdx%>"><%=xIdx%></option><%
												end if
										  next%></select>
									<font color="white"> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</font>
								</td>
						</table>	
					</td>
					<td width="25%"><label style="WIDTH: 75px" width="75"></label></td>
					</tr>
				</table>			
<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
					<td width="25%" align="right"><input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75" onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></td>
					<td width="50%" align="center">
						<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
								<tr>		
								<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<font color="white">件数：</font>
									<font color="white"><strong><% = agintRcdCnt %></strong></font>
									<font color="white">件 (</font>
									<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><option value="<%=i%>" selected><%=i%></option><%
										else
											%><option value="<%=i%>"><%=i%></option><%
										end if
									next%></select>
									<font color="white"> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</font>
								</td>
								</tr>
						</table>	
					</td>
					<td width="25%" align="left"><label style="WIDTH: 75px" width="75"></label></td>
					</tr>
				</table>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr><td width="25%" align="right"><input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75" onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></td>
					<td width="50%" align="center">
						<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
								<tr>		
								<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<font color="white">件数：</font>
									<font color="white"><strong><% = agintRcdCnt %></strong></font>
									<font color="white">件 (</font>
									<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><option value="<%=i%>" selected><%=i%></option><%
										else
											%><option value="<%=i%>"><%=i%></option><%
										end if
									next%></select>
									<font color="white"> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</font>
								</td>
								</tr>	
						</table>	
					</td>
					<td width="25%" align="left"><input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" width="75" onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></td></tr>
				</table>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr><td width="25%" align="right"><label style="WIDTH: 75px" width="75"></label></td>
					<td width="50%" align="center">
						<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
								<tr>			
								<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<font color="white">件数：</font>
									<font color="white"><strong><% = agintRcdCnt %></strong></font>
									<font color="white">件 (</font>
									<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><option value="<%=i%>" selected><%=i%></option><%
										else
											%><option value="<%=i%>"><%=i%></option><%
										end if
									next%></select>
									<font color="white"> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</font>
								</td>
								</tr>
						</table>	
					</td><td width="25%" align="left"><input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" width="75" onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></td>
					</tr>
				</table>			
<%	
		end select
%>
			</td>
			<td width="28%" align="left">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
					<td>
						<input type="button" value="<%= Request("hidBtnMode") %>" name="btnSentaku" style="WIDTH: 75px" width="75" onclick="if (afNumChk()){afBtnSet()}">
					</td>
					<td>
						<input type="button" value="全件" name="btnSentaku" style="WIDTH: 75px" width="75" onclick="frmMeisai.hidPhase.value=<%= agintBtnAllFlg %>;frmMeisai.hidKensakuHoukou.value=0;
								 frmMeisai.hidRcdNumber.value=0;frmMeisai.submit();">
					</td>
			
					<td>
						<input type="reset" value="入力リセット" name="btnReset" style="WIDTH: 75px" width="75">
					</td>
					</tr>
				</table>
					
			</td>

		</tr>
	
	</table>

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
<%			if	agintJyouken	=	0	then
				if	 agintSortJyun	=	1	then	%>
				
					<td width="120px" height="10px" align="center"><font color="white">地区名</td></font>
			<%	else					%>
					<td width="120px" height="10px" align="center"><font color="white">業態名</td></font>
			<%	end if			
			end	if						%>
			<td width="170px" height="14px" align="center">
				<label id="Meisyo">
			</td>
			<td width="60px" height="14px" align="center">
				<font color="white">発注分類</font>
			</td>
			<td width="210px" height="14px" align="center">
				<font color="white">発注分類名</font>
			</td>
			<td width="40px" height="14px" align="center">
				<font color="white">選択</font>
			</td>
			<td width="60px" height="14px" align="center">
				<font color="white">優先順位</font>
			</td>
			<td width="80px" height="14px" align="center">
				<font color="white">取扱終了日</font>
			</td>
		</tr>
<%	if	agintPhase	<>	("2" or "5")  and	agintRcdCnt <> 0  then	%>
		<%
		agintI = 0
		Do until agintI > ubound(agvalTblData,2)
            '背景色制御
            If agvalTblData(10,agintI) = "1" Then
                '終了フラグ = 1(終了)の場合はグレー
                xBackColor = "darkgray"
            Else
                xBackColor = MASTER_TABLE_FIELD
            End If

			%>
			<tr height="10px" bgcolor="<% = xBackColor %>">
			<%	if	agintJyouken	=	0	then	%>
						<td width="120px" height="10px" align="left"><% = agvalTblData(9,agintI) %></td>
			<%	end if	%>	
				<!--KEY名-->		<!--店舗 or 業態-->
				<td width="170px" height="10px" align="left"><% = agvalTblData(8,agintI) %></td>
				<input type="hidden" name="hidkeyCD<%=agintI%>" value="<%=agvalTblData(3,agintI) %>">	
				<!--発注分類CD-->
				<td width="60px" height="10px" align="right"><% = agvalTblData(4,agintI) %>
					<input type="hidden" name="hidHachubunCD<%=agintI%>" value="<%=agvalTblData(4,agintI)%>">
				</td>
				<!--発注分類名-->	
				<td width="210px" height="10px" align="left"><% = agvalTblData(7,agintI) %></td>
				<!--選択-->
				<td width="40px" height="10px" align="center">
					<%	if (agvalTblData(6,agintI)="0") then %>
							<input name="chkSentaku<%=agintI%>" type="checkbox" id="chkSentaku" value="1" onclick="frmMeisai.hidUpFlg.value=1;
										 parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;">
					<%	else %>
							<input name="chkSentaku<%=agintI%>" type="checkbox" id="chkSentaku" value="1" onclick="frmMeisai.hidUpFlg.value=1;
										 parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;" checked>
					<%	end if %>
					
				</td>
				<!--優先順位-->
				<td width="60px" height="10px" align="center">
					<%	if (agvalTblData(5,agintI) = "9999") then %>
							<input name="txtJuni<%=agintI%>" style="ime-mode:disabled;text-align:right" style="WIDTH: 60px" maxlength="4" value onchange="frmMeisai.hidUpFlg.value=1;
											  parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1">
					
					<%	else %>
							<input name="txtJuni<%=agintI%>" style="ime-mode:disabled;text-align:right" style="WIDTH: 60px" maxlength="4" value="<% = agvalTblData(5,agintI) %>" onchange="frmMeisai.hidUpFlg.value=1;
									  parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1">
					<%	end if %>
					
				</td>
				<!--取扱終了日-->
				<td width="80px" height="10px" align="center">
                    <% = agvalTblData(11,agintI) %>
				</td>
			</tr>
				
			<%
							  
			agintI = agintI + 1
		Loop
		%>
		<input type="hidden" name="hidMeisaiCnt" value="<%= cint(ubound(agvalTblData,2) + 1) %>">	<!--明細件数-->
<%	else	%>
	<input type="hidden" name="hidMeisaiCnt" value="0">	<!--明細件数-->
<%	end	if	%>
	</table>
	
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">			<!--企業CD-->
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">				<!--ﾕｰｻﾞｰID-->
	<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
<%	if	agintJyouken	=	0	then%>
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">		<!--店舗CD-->
<%	else%>
		<input type="hidden" name="selGyotaiList" value="<% = agstrGyotaiCd %>">	<!--業態CD-->
<%	end if%>
	<input type="hidden" name="hidPhase" value="<%= agintPhase %>">					<!--ﾌｪｲｽﾞ-->
	<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<input type="hidden" name="SortJyun" value="<%= agintSortJyun %>">				<!--ソート順-->
	<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->
	<input type="hidden" name="hidUpFlg" value="0">									<!--更新ﾌﾗｸﾞ-->
	<input type="hidden" name="hidBtnMode" value="<%= Request("hidBtnMode")%>">		<!--ﾎﾞﾀﾝﾓｰﾄﾞ-->
	<input type="hidden" name="hidSessionID" value="<%= agstrSessionID %>">			<!--ｾｯｼｮﾝID-->
	<input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">				<!--作成日付-->
	<input type="hidden" name="hidTenpoKbn" value="<%= agintTenpoKbn %>">			<!--店舗区分-->
	<input type="hidden" name="hidKidou" value="<%=agintKidou%>">					<!--起動元判断フラグ-->
	<input type="hidden" name="rdoJyouken" value="<%=agintJyouken%>">				<!--検索条件-->
	<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">				<!--検索条件-->
	<input type="hidden" name="hidShokuzaiCD" value="<%= agintShokuzaiCD %>">		<!--食材CD-->
	<input type="hidden" name="txtHachuNM" value="<% = agintHachuNM %>">				<!--発注部類名-->
	<input type="hidden" name="hidBtnAllFlg" value="<%= agintBtnAllFlg %>">			<!--全件ボタン-->
	
	<input type="hidden" name="hidFromGMF210" value="<%= Request("hidFromGMF210") %>">		<!--業者食材マスタ画面遷移フラグ-->
	
	<!--    END    -->

	</form>
	</center>
	
	</body>
	

	</html>
	
<script type="text/javascript">
<!--
<%
	call csFuncIsCode
%>

function afNumChk()
{

<%	if	 agintRcdCnt <> 0  then	
		 for agintI = 0 to ubound(agvalTblData,2)
%>
			if (csFuncIsCode(document.frmMeisai.txtJuni<%=agintI%>,0)==false){return false};<% 
		next
	end if	%>
	
	return true;
			
}

function afmeisyo(apflg)
{
//apFlg=0･･･業態別
//apFlg=1･･･店舗別
var apstrHTML;

	
		if	(apflg	==	0){
			Meisyo.innerHTML='<font color=white>店舗名</font>';}
		else{
			Meisyo.innerHTML='<font color=white>業態名</font>';}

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
Sub asSet_Join
'************************************************************************
'*  関数名　　: asSet_Join 
'*  版数　　　: 001
'*  機能概要　: Join TBL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/19 Ver 001 版数を001とする  by 井上
'************************************************************************

Dim aplngIdx

	agstrJoin = ""
	agstrJoin =	agstrJoin & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ2 " 
	if	agintJyouken	= 1	then				
		'業態選択時 
		agstrJoin = agstrJoin & "inner join M_業態 on " 
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD = M_業態.企業CD and "
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD = M_業態.業態CD "
		agstrJoin = agstrJoin & "inner join M_業態発注分類 on "
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD = M_業態発注分類.企業CD and " 
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD = M_業態発注分類.業態CD and "     
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD = M_業態発注分類.発注分類CD " 
	else
		'店舗選択時 
		agstrJoin = agstrJoin & "inner join M_店舗 on "
		agstrJoin = agstrJoin & " WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD = M_店舗.企業CD AND " 
		agstrJoin = agstrJoin & " WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD = M_店舗.店舗CD  "
		agstrJoin = agstrJoin & "inner join M_地区 on " 
		agstrJoin = agstrJoin & "M_地区.企業CD = M_店舗.企業CD and "
		agstrJoin = agstrJoin & "M_地区.地区CD = M_店舗.地区CD "		
		agstrJoin = agstrJoin & "inner join M_発注分類 on " 
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD = M_発注分類.企業CD and "
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD = M_発注分類.店舗CD and "
		agstrJoin = agstrJoin & "WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD = M_発注分類.発注分類CD "
		agstrJoin = agstrJoin & "inner join M_業態 on " 
		agstrJoin = agstrJoin & "M_業態.企業CD = M_店舗.企業CD and "
		agstrJoin = agstrJoin & "M_業態.業態CD = M_店舗.業態CD "
	end if

end sub
%>
<%
Sub asSet_Where
'************************************************************************
'*  関数名    : asSet_Where 
'*  機能概要  : 検索条件文作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2004/1/18 Ver 001 版数を001とする  by 井上
'*            : Rev 14.7.29 発注分類名指定検索時にエラーとなるバグ修正 by 鈴木
'************************************************************************

Dim aplngIdx

	
	agstrWhere = ""
	agstrWhere = agstrWhere &	"WHERE WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID ='" & agstrSessionID
	agstrWhere = agstrWhere &	"' AND WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時 = '" & agstrSysDate & "' " 
	agstrWhere = agstrWhere &	"  AND  "

	'企業CD
	agstrWhere = agstrWhere &   "WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD=" & aglngKigyoCd & " "
	
	if agintJyouken = 0 then
	'店舗選択時
		if agstrTenpoCd <> "NOSELECT" then
			agstrWhere = agstrWhere & " and WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD in (" & agstrTenpoCd & ")"
		end if
	else
	'業態選択時 
		if agstrGyotaiCd <> "NOSELECT" then
			agstrWhere = agstrWhere & " and WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD in (" & agstrGyotaiCd & ")"
		end if
	end if
	
	'発注分類名
	if agintHachuNM <> "" then
		if agintJyouken = 0 then
			'店舗選択時
			agstrWhere = agstrWhere & " AND M_発注分類.発注分類名称 LIKE '%" & agintHachuNM & "%' "
		Else
			'業態選択時
			agstrWhere = agstrWhere & " AND M_業態発注分類.発注分類名称 LIKE '%" & agintHachuNM & "%' "
		End If
		
	else
		agintHachuNM = ""
	end if


end sub
%>
<%
Sub asSet_Order
'************************************************************************
'*  関数名　　: asSet_Order 
'*  版数　　　: 001
'*  機能概要　: 検索順
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/1/18 Ver 001 版数を001とする  by 井上
'************************************************************************

Dim aplngIdx

	
	agstrOrder = ""
	agstrOrder = agstrOrder &	"ORDER BY "
	if	agintJyouken	=	0	then	'条件：店舗
		select case agintSortJyun
		case "0"			
			'業態選択時
			agstrOrder	=	agstrOrder & "M_業態.業態CD, WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD  "
		case "1"
			'地区選択時 
			agstrOrder	=	agstrOrder & "M_地区.地区CD, WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD, WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
		case "2"
			'店舗選択時 
			agstrOrder	=	agstrOrder & "WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD, WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
		end select
	else							'条件：業態
		agstrOrder	=	agstrOrder & "WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD, WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
	end	if
end sub
%>
<%
Function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  機能概要　: マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2004/01/14 Ver 001 版数を001とする  by 井上
'*  更新履歴　: 2009/11/25 Rev9.11.25  閉店非表示対応 by 池松
'*  更新履歴　: Rev 11.12.19 終了食材背景グレー表示処理追加 by 田坂
'*  更新履歴　: Rev 13.6.29  使用食材選択マスタの設定が反映されていない不具合を修正 by 田坂
'*  更新履歴　: Rev 13.7.5   店舗仕入先選択マスタの設定が反映されていない不具合を修正 by 田坂
'*  更新履歴　: Rev 13.8.2   半製品選択時、検索結果無しになる不具合を修正 by 田坂
'************************************************************************
	dim	xIdx
	dim	aglngRecCnt

	afCreateWkData=false
	
	' ---- add-sta (Rev 9.11.25) by y.ikematsu ----	
	'決算月取得
	if not (afGetHiduke()) then
		agintError = 99
		exit function
	end if
	' ---- add-end (Rev 9.11.25) by y.ikematsu ----	
	
	'システム日付・セッションID取得
	agstrSysDate	= cfSetDatetime()	
		
	'DB接続
	call cfConnectDatabase
	
	'食材の入力チェック
	if agintShokuzaiCD = "" then
		call asMsgHTML("食材が選択されていません。","食材検索を行ってください。")
		exit function
	end if
	
	If (agintJyouken = 0) Then
        '検索条件：店舗の場合
        agstrSql = ""
        agstrSql = agstrSql & " SELECT"
        agstrSql = agstrSql & "     M_発注分類.企業CD"
        agstrSql = agstrSql & "     , M_発注分類.店舗CD"
        agstrSql = agstrSql & "     , M_発注分類.発注分類CD"
        agstrSql = agstrSql & "     , M_発注分類.発注分類名称"
        agstrSql = agstrSql & "     , CASE "
        agstrSql = agstrSql & "         WHEN ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS NULL "
        agstrSql = agstrSql & "         THEN 9999 "
        agstrSql = agstrSql & "         ELSE ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        agstrSql = agstrSql & "         END 優先順位"
        agstrSql = agstrSql & "     , CASE "
        agstrSql = agstrSql & "         WHEN ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "
        agstrSql = agstrSql & "         THEN 0 "
        agstrSql = agstrSql & "         ELSE 1 "
        agstrSql = agstrSql & "         END 選択"
        agstrSql = agstrSql & "     , CASE "
        agstrSql = agstrSql & "         WHEN 企業店舗食材.新仕入先開始日 <= CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "         THEN CASE "
        agstrSql = agstrSql & "             WHEN 企業店舗食材.新取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "             THEN 1 "
        agstrSql = agstrSql & "             ELSE 0 "
        agstrSql = agstrSql & "             END "
        agstrSql = agstrSql & "         ELSE CASE "
        agstrSql = agstrSql & "             WHEN 企業店舗食材.取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "             THEN 1 "
        agstrSql = agstrSql & "             ELSE 0 "
        agstrSql = agstrSql & "             END "
        agstrSql = agstrSql & "         END 終了フラグ"
        agstrSql = agstrSql & "     , ISNULL(CASE "
        agstrSql = agstrSql & "         WHEN 企業店舗食材.新仕入先開始日 <= CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "         THEN 企業店舗食材.新取扱終了日 "
        agstrSql = agstrSql & "         ELSE 企業店舗食材.取扱終了日 "
        agstrSql = agstrSql & "         END,'9999/99/99') 取扱終了日"
        agstrSql = agstrSql & "     ,   ｵｰﾀﾞﾌﾞｯｸ.登録日付 "	'2013/05/07 add sato
        agstrSql = agstrSql & " FROM"
        agstrSql = agstrSql & "     M_発注分類 "
        agstrSql = agstrSql & "     LEFT JOIN ( "
        agstrSql = agstrSql & "         SELECT"
        agstrSql = agstrSql & "             企業CD"
        agstrSql = agstrSql & "             , 店舗CD"
        agstrSql = agstrSql & "             , 発注分類CD"
        agstrSql = agstrSql & "             , 食材CD"
        agstrSql = agstrSql & "             , 優先順位 "
        agstrSql = agstrSql & "             , 登録日付 "	'2013/05/07 add sato
        agstrSql = agstrSql & "         FROM"
        agstrSql = agstrSql & "             M_ｵｰﾀﾞﾌﾞｯｸ "
        agstrSql = agstrSql & "         WHERE"
        agstrSql = agstrSql & "             企業CD = " & aglngKigyoCd
        agstrSql = agstrSql & "             AND 食材CD = '" & agintShokuzaiCD & "'"
        agstrSql = agstrSql & "     ) AS ｵｰﾀﾞﾌﾞｯｸ "
        agstrSql = agstrSql & "         ON M_発注分類.企業CD = ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        agstrSql = agstrSql & "         AND M_発注分類.店舗CD = ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        agstrSql = agstrSql & "         AND M_発注分類.発注分類CD = ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        
        
        '2013/05/10 upd sato
        'agstrSql = agstrSql & "     INNER JOIN ( "
        agstrSql = agstrSql & "     LEFT JOIN ( "
        
        agstrSql = agstrSql & "         SELECT"
        agstrSql = agstrSql & "             * "
        agstrSql = agstrSql & "         FROM"
        agstrSql = agstrSql & "             VM_企業店舗食材 "
        agstrSql = agstrSql & "         WHERE"
        agstrSql = agstrSql & "             企業食材CD = '" & agintShokuzaiCD & "'"
        agstrSql = agstrSql & "     ) AS 企業店舗食材 "
        agstrSql = agstrSql & "         ON M_発注分類.企業CD = 企業店舗食材.企業CD "
        agstrSql = agstrSql & "         AND M_発注分類.店舗CD = 企業店舗食材.店舗CD "

        '使用食材選択マスタで選択を外された業態を検索結果から除外
        agstrSql = agstrSql & "     LEFT JOIN M_店舗 "
        agstrSql = agstrSql & "         ON M_店舗.企業CD = M_発注分類.企業CD "
        agstrSql = agstrSql & "         AND M_店舗.店舗CD = M_発注分類.店舗CD "
        agstrSql = agstrSql & "     LEFT JOIN M_使用食材選択 AS TMP_使用食材選択_業態 "
        agstrSql = agstrSql & "         ON TMP_使用食材選択_業態.企業CD = M_店舗.企業CD "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_業態.KeyCD = M_店舗.業態CD "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_業態.区分 = 0 "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_業態.企業食材CD = '" & agintShokuzaiCD & "'"

        '使用食材選択マスタで選択を外された店舗を検索結果から除外
        agstrSql = agstrSql & "     LEFT JOIN M_使用食材選択 AS TMP_使用食材選択_店舗 "
        agstrSql = agstrSql & "         ON TMP_使用食材選択_店舗.企業CD = M_発注分類.企業CD "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_店舗.KeyCD = M_発注分類.店舗CD "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_店舗.区分 = 1 "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_店舗.企業食材CD = '" & agintShokuzaiCD & "'"

        agstrSql = agstrSql & "     LEFT JOIN M_店舗詳細 "
        agstrSql = agstrSql & "         ON M_発注分類.企業CD = M_店舗詳細.企業CD "
        agstrSql = agstrSql & "         AND M_発注分類.店舗CD = M_店舗詳細.店舗CD "
        agstrSql = agstrSql & "     LEFT JOIN M_企業修正 "
        agstrSql = agstrSql & "         ON M_発注分類.企業CD = M_企業修正.企業CD "

        '店舗仕入先選択マスタで選択を外された店舗を検索結果から除外
        agstrSql = agstrSql & "     LEFT JOIN M_店舗仕入先選択 "
        agstrSql = agstrSql & "         ON M_店舗仕入先選択.店舗CD = M_発注分類.店舗CD "
        agstrSql = agstrSql & "         AND M_店舗仕入先選択.企業CD = M_発注分類.企業CD "
        If agintKidou = 1 Then
            '仕入先ログイン時
            agstrSql = agstrSql & "     AND M_店舗仕入先選択.仕入先CD = " & Session("wk_ComCD")
		Else
            '企業ログイン時
			agstrSql = agstrSql & "     AND M_店舗仕入先選択.仕入先CD = 企業店舗食材.仕入先CD "
        End If

        agstrSql = agstrSql & " WHERE"
        agstrSql = agstrSql & "     M_発注分類.企業CD = " & aglngKigyoCd
        agstrSql = agstrSql & "     AND ( "
        agstrSql = agstrSql & "         CASE "
        agstrSql = agstrSql & "             WHEN M_店舗詳細.ASPITデータ終了日付 <> '9999/99/99' "
        agstrSql = agstrSql & "             THEN CONVERT( "
        agstrSql = agstrSql & "                 VARCHAR"
        agstrSql = agstrSql & "                 , DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITデータ終了日付)"
        agstrSql = agstrSql & "                 , 111"
        agstrSql = agstrSql & "             ) "
        agstrSql = agstrSql & "             ELSE '9999/99/99' "
        agstrSql = agstrSql & "             END"
        agstrSql = agstrSql & "     ) >= '" & agstrDateG_F & "'"

        '使用食材選択マスタで選択を外された業態を検索結果から除外
        agstrSql = agstrSql & "     AND TMP_使用食材選択_業態.企業食材CD IS NULL "

        '使用食材選択マスタで選択を外された店舗を検索結果から除外
        agstrSql = agstrSql & "     AND TMP_使用食材選択_店舗.企業食材CD IS NULL "

        ''Rev 13.8.29 未承認が含まれなくなったバグ修正
        '店舗仕入先選択マスタで選択を外された店舗を検索結果から除外(半製品は仕入先CDがNULLなので表示可)
        'agstrSql = agstrSql & "     AND ((企業店舗食材.半製品区分 = 0 AND M_店舗仕入先選択.企業CD IS NOT NULL) OR 企業店舗食材.半製品区分 = 1) "
        If agintKidou = 1 Then
            '仕入先ログイン時
            agstrSql = agstrSql & "     AND (企業店舗食材.企業食材CD IS NULL OR (((企業店舗食材.半製品区分 = 0 AND M_店舗仕入先選択.企業CD IS NOT NULL) OR 企業店舗食材.半製品区分 = 1))) "
            agstrSql = agstrSql & "     AND M_店舗仕入先選択.仕入先CD = " & Session("wk_ComCD")
        Else
            agstrSql = agstrSql & "     AND ((企業店舗食材.半製品区分 = 0 AND M_店舗仕入先選択.企業CD IS NOT NULL) OR 企業店舗食材.半製品区分 = 1) "
        End If
	Else
        '検索条件：業態の場合
        agstrSql = ""
        agstrSql = agstrSql & " SELECT"
        agstrSql = agstrSql & "     M_業態発注分類.企業CD"
        agstrSql = agstrSql & "     , M_業態発注分類.業態CD"
        agstrSql = agstrSql & "     , M_業態発注分類.発注分類CD"
        agstrSql = agstrSql & "     , M_業態発注分類.発注分類名称"
        agstrSql = agstrSql & "     , CASE "
        agstrSql = agstrSql & "         WHEN ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS NULL "
        agstrSql = agstrSql & "         THEN 9999 "
        agstrSql = agstrSql & "         ELSE ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        agstrSql = agstrSql & "         END 優先順位"
        agstrSql = agstrSql & "     , CASE "
        agstrSql = agstrSql & "         WHEN ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "
        agstrSql = agstrSql & "         THEN 0 "
        agstrSql = agstrSql & "         ELSE 1 "
        agstrSql = agstrSql & "         END 選択"
        agstrSql = agstrSql & "     , CASE "
        agstrSql = agstrSql & "         WHEN 企業業態食材.新仕入先開始日 <= CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "         THEN CASE "
        agstrSql = agstrSql & "             WHEN 企業業態食材.新取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "             THEN 1 "
        agstrSql = agstrSql & "             ELSE 0 "
        agstrSql = agstrSql & "             END "
        agstrSql = agstrSql & "         ELSE CASE "
        agstrSql = agstrSql & "             WHEN 企業業態食材.取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "             THEN 1 "
        agstrSql = agstrSql & "             ELSE 0 "
        agstrSql = agstrSql & "             END "
        agstrSql = agstrSql & "         END 終了フラグ"
        agstrSql = agstrSql & "     , ISNULL(CASE "
        agstrSql = agstrSql & "         WHEN 企業業態食材.新仕入先開始日 <= CONVERT(VARCHAR, GETDATE(), 111) "
        agstrSql = agstrSql & "         THEN 企業業態食材.新取扱終了日 "
        agstrSql = agstrSql & "         ELSE 企業業態食材.取扱終了日 "
        agstrSql = agstrSql & "         END,'9999/99/99') 取扱終了日"
        agstrSql = agstrSql & "     ,   ｵｰﾀﾞﾌﾞｯｸ.登録日付 "	'2013/05/07 add sato
        agstrSql = agstrSql & " FROM"
        agstrSql = agstrSql & "     M_業態発注分類 "
        agstrSql = agstrSql & "     LEFT JOIN ( "
        agstrSql = agstrSql & "         SELECT"
        agstrSql = agstrSql & "             * "
        agstrSql = agstrSql & "         FROM"
        agstrSql = agstrSql & "             M_業態ｵｰﾀﾞﾌﾞｯｸ "
        agstrSql = agstrSql & "         WHERE"
        agstrSql = agstrSql & "             企業CD = " & aglngKigyoCd
        agstrSql = agstrSql & "             AND 食材CD = '" & agintShokuzaiCD & "'"
        agstrSql = agstrSql & "     ) AS ｵｰﾀﾞﾌﾞｯｸ "
        agstrSql = agstrSql & "         ON M_業態発注分類.企業CD = ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        agstrSql = agstrSql & "         AND M_業態発注分類.業態CD = ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        agstrSql = agstrSql & "         AND M_業態発注分類.発注分類CD = ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        
        '2013/05/10 upd sato
        'agstrSql = agstrSql & "     INNER JOIN ( "
        agstrSql = agstrSql & "     LEFT JOIN ( "
        
        agstrSql = agstrSql & "         SELECT"
        agstrSql = agstrSql & "             * "
        agstrSql = agstrSql & "         FROM"
        agstrSql = agstrSql & "             VM_企業業態食材 "
        agstrSql = agstrSql & "         WHERE"
        agstrSql = agstrSql & "             企業食材CD = '" & agintShokuzaiCD & "'"
        agstrSql = agstrSql & "     ) AS 企業業態食材 "
        agstrSql = agstrSql & "         ON M_業態発注分類.企業CD = 企業業態食材.企業CD "
        agstrSql = agstrSql & "         AND M_業態発注分類.業態CD = 企業業態食材.業態CD "

        '使用食材選択マスタで選択を外された業態を検索結果から除外
        agstrSql = agstrSql & "     LEFT JOIN M_使用食材選択 AS TMP_使用食材選択_業態 "
        agstrSql = agstrSql & "         ON TMP_使用食材選択_業態.企業CD = M_業態発注分類.企業CD "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_業態.KeyCD = M_業態発注分類.業態CD "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_業態.区分 = 0 "
        agstrSql = agstrSql & "         AND TMP_使用食材選択_業態.企業食材CD = '" & agintShokuzaiCD & "'"

        agstrSql = agstrSql & " WHERE"
        agstrSql = agstrSql & "     M_業態発注分類.企業CD = " & aglngKigyoCd

        '使用食材選択マスタで選択を外された業態を検索結果から除外
        agstrSql = agstrSql & "     AND TMP_使用食材選択_業態.企業食材CD IS NULL "
	End	If	

	select case cfMkArraySearchData(agstrSql,agintHacchuDataCnt,agstrHacchuDataTbl,True)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asMsgHTML("検索データはありませんでした","")
			exit function
		case SQL_SUCCESS
	end select

	'DB接続
	call cfConnectDatabase
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	'===============================更新==================================
	for xIdx = 0 to ubound(agstrHacchuDataTbl,2)
        agstrSql = ""
        agstrSql = agstrSql & " INSERT "
        agstrSql = agstrSql & " INTO WM_ｵｰﾀﾞﾌﾞｯｸ2( "
        agstrSql = agstrSql & "     SESSIONID"
        agstrSql = agstrSql & "     , 作成日時"
        agstrSql = agstrSql & "     , 企業CD"
        agstrSql = agstrSql & "     , KEYCD"
        agstrSql = agstrSql & "     , 発注分類CD"
        agstrSql = agstrSql & "     , 優先順位"
        agstrSql = agstrSql & "     , 選択"
        agstrSql = agstrSql & "     , 検索ﾌﾗｸﾞ"
        agstrSql = agstrSql & "     , 食材CD"
        agstrSql = agstrSql & "     , 終了フラグ"
        agstrSql = agstrSql & "     , 取扱終了日"
        agstrSql = agstrSql & "     , 登録日付"	'2013/05/17 add sato
        agstrSql = agstrSql & " ) "
        agstrSql = agstrSql & " VALUES ( "
        agstrSql = agstrSql & "     " & agstrSessionID                      'SESSIONID
        agstrSql = agstrSql & "     , '" & agstrSysDate & "'"               '作成日時
        agstrSql = agstrSql & "     , " & aglngKigyoCd                      '企業CD
        agstrSql = agstrSql & "     , " & agstrHacchuDataTbl(1,xIdx)        'KEYCD
        agstrSql = agstrSql & "     , " & agstrHacchuDataTbl(2,xIdx)        '発注分類CD
        agstrSql = agstrSql & "     , " & agstrHacchuDataTbl(4,xIdx)        '優先順位
        agstrSql = agstrSql & "     , " & agstrHacchuDataTbl(5,xIdx)        '選択
        agstrSql = agstrSql & "     , 0"                                    '検索ﾌﾗｸﾞ
        agstrSql = agstrSql & "     , '" & agintShokuzaiCD & "'"            '食材CD
        agstrSql = agstrSql & "     , " & agstrHacchuDataTbl(6,xIdx)        '終了フラグ
        agstrSql = agstrSql & "     , '" & agstrHacchuDataTbl(7,xIdx) & "'" '取扱終了日
        agstrSql = agstrSql & "     , '" & agstrHacchuDataTbl(8,xIdx) & "'" '登録日付 2013/05/17 add sato
        agstrSql = agstrSql & " ) "

		if cfExecSql(agstrSQL) = false then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			call cfCloseDatabase 
			agintError = 99
			exit function
		end if
	next

	'===============================END==================================
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'DB接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2004/01/14 Ver 001 版数を001とする  by 井上
'*  更新履歴　: Rev 12.1.4 取扱終了日ラベルだけ(日付無し)が表示されるバグを修正 by 田坂
'************************************************************************
Dim xSql
	xSql = "SELECT ISNULL(MAX(CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'" 
	xSql = xSql & " THEN VM_企業店舗食材.取扱終了日 ELSE VM_企業店舗食材.新取扱終了日 END),'9999/99/99') 取扱終了日" 
	xSql = xSql & " FROM VM_企業店舗食材" 
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 企業食材CD='" & agintShokuzaiCD & "'"
	select case cfGetSearchData(xSql,agstrEndDate,True)
	case SQL_DATA_NONE
		Call asMsgHTML("検索データはありませんでした","")
	case SQL_NG
		Call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
	end select
	
	call asSet_Where
	call asSet_Join
	call asSet_Order		
	'検索開始レコード位置設定 
	agintRcdCnt = 0


    agstrSql = ""
    agstrSql = agstrSql & " SELECT"
    agstrSql = agstrSql & "     WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID"
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時"
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD"
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD"
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD"
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.優先順位"
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.選択"
	if agintJyouken	= 0	then
        '検索条件：店舗選択の場合
        agstrSql = agstrSql & "     , M_発注分類.発注分類名称"
        agstrSql = agstrSql & "     , M_店舗.店舗名称"
		select case	agintSortJyun
		case 0 '業態順
			agstrSQL = agstrSQL & ", M_業態.業態名称 "
		case 1 '地区順
			agstrSQL = agstrSQL & ", M_地区.地区名称 "
		case 2 '店舗順
			agstrSQL = agstrSQL & ", M_業態.業態名称 "
		end	select								
	else
        '検索条件：業態選択の場合
        agstrSql = agstrSql & "     , M_業態発注分類.発注分類名称"
        agstrSql = agstrSql & "     , M_業態.業態名称"
        agstrSql = agstrSql & "     , 0 AS 地区名称 "
	end if
    agstrSql = agstrSql & "     , WM_ｵｰﾀﾞﾌﾞｯｸ2.終了フラグ "
    agstrSql = agstrSql & "     , CASE WM_ｵｰﾀﾞﾌﾞｯｸ2.取扱終了日 "
    agstrSql = agstrSql & "       WHEN '9999/99/99' THEN '　' "
    agstrSql = agstrSql & "       ELSE WM_ｵｰﾀﾞﾌﾞｯｸ2.取扱終了日 "
    agstrSql = agstrSql & "       END "

    'JOIN
	agstrSQL = agstrSQL &  agstrJoin

    'WHERE
	agstrSQL = agstrSQL &  agstrWhere
	
	select case agintPhase
	'選択のみ表示
	case "2"
	'選択分
		agstrSQL = agstrSQL & " AND 選択 = 1 "
	case "5"
	'未選択のみ表示・未選択
		agstrSQL = agstrSQL & " AND 選択 = 0 "
	case else
	'検索・全件
	end select

    'ORDER
	agstrSQL = agstrSQL &  agstrOrder

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)

	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		select case	Request("hidPhase")
		case "2"
			agintResultFlg	=	BUTTON_NONE	
			call asEditHTML
		case "5"
			agintResultFlg	=	BUTTON_NONE	
			call asEditHTML
		case else			
			call asMsgHTML("検索データはありませんでした","")
		end	select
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
'*  更新履歴　　　: 2004/01/14 Ver 001 版数を001とする  by 井上
'************************************************************************

Dim apintJuni		

Dim	apintSentaku
Dim apintindex
Dim apintHachubunCD		'発注分類コード
Dim apintkeyCD			'店舗 OR 業態
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
	
On Error Resume Next
	
	afWkUpdate=false
	
	if	cint(request("hidMeisaiCnt")) 	=	0	then	'明細表示無し
		afWkUpdate=true
		exit function
	end	if

	'DB接続
	call cfConnectDatabase

	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	'===============================更新==================================
	for apintindex = 0 to cint(request("hidMeisaiCnt")) -1  
	
		apintJuni = request("txtJuni" & apintindex & "")
		apintHachubunCD = request("hidHachubunCD" & apintindex & "")
		apintkeyCD = request("hidkeyCD" & apintindex & "")

		if (Request("chkSentaku" & apintindex)="") then
			apintSentaku = 0	'未選択
		else
			apintSentaku = 1	'選択
		end if
				
		agstrSQL = "update WM_ｵｰﾀﾞﾌﾞｯｸ2 set "
		if	apintJuni	=	""	then
			agstrSQL = agstrSQL & " 優先順位 = 9999"	
		else
			agstrSQL = agstrSQL & " 優先順位 = "	& apintJuni
		end	if
		agstrSQL = agstrSQL & ", 選択 = "	& apintSentaku
		agstrSQl = agstrSQL & " where 企業CD = " & aglngKigyocd
		agstrSQl = agstrSQL & " and KEYCD = " & apintkeyCD
		agstrSQL = agstrSQl & " and 発注分類CD = " & apintHachubunCD 
		agstrSQL = agstrSQl & " and 食材CD = '" & agintShokuzaiCD & "'"
		agstrSQL = agstrSQL & " and SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"	

		if cfExecSql(agstrSQL) = false then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				call cfCloseDatabase 
				agintError = 99
				exit function
			end if	
	next
	'===============================END==================================

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'DB接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　　　: 2004/01/14 Ver 001 版数を001とする  by 井上
'************************************************************************

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false


	'DB接続
	call cfConnectDatabase

	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	'===============================更新==================================
	'===============================削除==================================
	if	agintJyouken	=	0	then
		agstrSQl = "DELETE M_ｵｰﾀﾞﾌﾞｯｸ FROM M_ｵｰﾀﾞﾌﾞｯｸ "
		agstrSQl =	agstrSQl	&	"INNER JOIN WM_ｵｰﾀﾞﾌﾞｯｸ2 ON "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD=M_ｵｰﾀﾞﾌﾞｯｸ.企業CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD=M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD=M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD=M_ｵｰﾀﾞﾌﾞｯｸ.食材CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID= "	&	agstrSessionID	&	" AND "		
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時=	 '"	&	agstrSysDate
		agstrSQl =	agstrSQl	&	"' where M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyocd 
		agstrSQl =	agstrSQl	&	" and M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = '" & agintShokuzaiCD & "'"
	else
		agstrSQl = "DELETE M_業態ｵｰﾀﾞﾌﾞｯｸ FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
		agstrSQl =	agstrSQl	&	"INNER JOIN WM_ｵｰﾀﾞﾌﾞｯｸ2 ON "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD=M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD=M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD=M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD=M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD AND "
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID= "	&	agstrSessionID	&	" AND "		
		agstrSQl =	agstrSQl	&	"WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時=	 '"	&	agstrSysDate
		agstrSQl =	agstrSQl	&	"' where M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyocd
		agstrSQl =	agstrSQl	&	" and M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = '" & agintShokuzaiCD & "'"
	end if

	select case cfExecSql(agstrSQL)
	case FALSE
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit function
	end select
	
	'★明日ここから！！
	'===============================追加==================================
	if	agintJyouken	=	0	then
		'2013/05/16 upd sato
'		agstrSQl = "insert into M_ｵｰﾀﾞﾌﾞｯｸ (企業CD,店舗CD,発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付)"
		agstrSQl = "insert into M_ｵｰﾀﾞﾌﾞｯｸ (企業CD,店舗CD,発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付,登録日付)"
		agstrSQL = agstrSQL & " select 企業CD,KEYCD,発注分類CD,食材CD,優先順位"
		
		'2013/05/16 upd sato
'		agstrSQL = agstrSQL & ",'" & agstrUserId & "','" & agstrSysDate & "' from WM_ｵｰﾀﾞﾌﾞｯｸ2"
		agstrSQL = agstrSQL & ",'" & agstrUserId & "','" & cfSetDatetime() & "'"
		agstrSQL = agstrSQL & ",CASE WHEN (登録日付 IS NULL or 登録日付 = '') THEN '" & cfSetDatetime() & "' ELSE 登録日付 END "
		agstrSQL = agstrSQL & " from WM_ｵｰﾀﾞﾌﾞｯｸ2"
		
		agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"
		agstrSQL = agstrSQl & " and 企業CD = " & aglngKigyocd
		agstrSQL = agstrSQL & " and 食材CD = '" & agintShokuzaiCD & "'"
		agstrSQL = agstrSQL & " and 選択 = 1"
	else
		'2013/05/16 upd sato
'		agstrSQl = "insert into M_業態ｵｰﾀﾞﾌﾞｯｸ (企業CD,業態CD,発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付)"
		agstrSQl = "insert into M_業態ｵｰﾀﾞﾌﾞｯｸ (企業CD,業態CD,発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付,登録日付)"
		agstrSQL = agstrSQL & " select 企業CD,KEYCD,発注分類CD,食材CD,優先順位"
		
		'2013/05/16 upd sato
'		agstrSQL = agstrSQL & ",'" & agstrUserId & "','" & agstrSysDate & "' from WM_ｵｰﾀﾞﾌﾞｯｸ2"
		agstrSQL = agstrSQL & ",'" & agstrUserId & "','" & cfSetDatetime() & "'"
		agstrSQL = agstrSQL & ",CASE WHEN (登録日付 IS NULL or 登録日付 = '') THEN '" & cfSetDatetime() & "' ELSE 登録日付 END "
		agstrSQL = agstrSQL & " from WM_ｵｰﾀﾞﾌﾞｯｸ2"

		agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"
		agstrSQL = agstrSQl & " and 企業CD = " & aglngKigyocd
		agstrSQL = agstrSQL & " and 食材CD = '" & agintShokuzaiCD & "'"
		agstrSQL = agstrSQL & " and 選択 = 1"
	end	if

	select case cfExecSql(agstrSQL)
		case FALSE
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit function
	end select
	'===============================END==================================

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	call cfCloseDatabase 

	afUpdate=true
	'Response.Write agstrSQL
	'Response.End 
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
'*  更新履歴　　　: 2004/01/14 Ver 001 版数を001とする  by 井上
'************************************************************************

	'HTML作成
	%>
	<% if (Request("hidUpFlg") = "3") then %>
		<body onload="parent.fraKensaku.document.frmKensaku.submit();">
	<% else %>
		<body onload="CommandRedrawNone();">
	<% end if%>
	
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><br><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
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
'*  更新履歴　　　: 2004/01/14 Ver 001 版数を001とする  by 井上
'************************************************************************

	if (apstrSel = "NOSELECT") then
		afNoSelectSet = 0
	else
		afNoSelectSet = apstrSel
	end if

end function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	afGetHiduke = false
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)
	
	agstrDateG_F = xstrDateG_F
	afGetHiduke = true

End function
%>