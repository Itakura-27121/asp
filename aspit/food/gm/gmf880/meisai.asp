<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 中本
'*                : 2005/07/20 Rev5.7.15 配送パターン追加対応 by 安倍
'************************************************************************

	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	
	dim agstrUserId					'引継ﾕｰｻﾞID
	
	Dim aglngTotalData				'検索データ総数
	Dim aglngHyoujikensu			'明細部に表示件数
	Dim aglngTaishoFrom				'引継対象期間From
	Dim aglngTaishoTo				'引継対象期間To
	Dim aglngShiiresakiCd			'引継仕入先コード	
	
	'取得データ列インデックス
	Const COL_SHIIRESAKICD = 0		'仕入先CD
	Const COL_EIGYOCD = 1			'営業所CD
	Const COL_EIGYONM = 2			'営業所略称
	Const COL_TENPOCD = 3			'店舗CD
	Const COL_TENPONM = 4			'店舗名称
	Const COL_KIGYOCD = 7			'企業CD
	Const COL_KIGYONM = 8			'企業名称
	Const COL_HIDUKE = 5			'日付
	Const COL_KYUKBN = 6			'休日区分
	Const COL_HACCHUBI = 9			'発注日
	Const COL_NOHINBI = 10			'納品日
	Const COL_HAISO_CD = 11			'配送パターンCD
	Const COL_HAISO_NAME = 12		'配送パターン名
	
	Dim agstrHiduke					'日付
	Dim agstrHacchubi				'発注日
	Dim agstrNohinbi				'納品日
	Dim agstrEigyoCd				'営業所CD
	Dim agstrKigyoCd				'企業CD
	Dim agstrTenpoCd				'店舗CD
	Dim agintKyujituKbn				'休日区分
	DIm agintUpdPhase				'更新ﾌﾗｸﾞ
	Dim agstrKigyoCd_L				'企業CD リストフレーム部
	Dim agstrHaisoCd_L				'配送パターンCD リストフレーム部
	Dim agstrHaisoCd_N				'配送パターンCD 入力フレーム部
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{
	frmIchiran.submit();		
	return true;
}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

//-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継ﾕｰｻﾞID
	agstrUserId = Session("LogonID")
	'引継仕入先コード
	aglngShiiresakiCd = Session("wk_ComCD")
	' リスト部企業CD
	agstrKigyoCd_L = Request("selKigyoList_L")
	' リスト部配送パターンCD
	agstrHaisoCd_L = Request("selHaiso_L")
	
	select case Request("hidUpFlg")
	'前／次ページボタン押下時（更新あり）	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call asMeisaiHTML
	'初期表示、前／次ページボタン押下時（更新なし）	
	case else
		'明細表示
		call asMeisaiHTML	
	end select

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'*            : 2005/07/15 Rev5.7.15 配送パターン追加対応 by 安倍	
'************************************************************************
	
	'初期検索時Session変数をセット
	if Request("hidKensakuHoukou") = "" then
		'引継明細部表示件数				
		aglngHyoujikensu = Request("selHyoujiKensuList")
		'引継対象期間From					
		if (Request("TaishoFrom_Month") < 10) then
			aglngTaishoFrom = Request("TaishoFrom_Year") & "/" & "0" & Request("TaishoFrom_Month")
		else
			aglngTaishoFrom = Request("TaishoFrom_Year") & "/" & Request("TaishoFrom_Month")
		end if
		if (Request("TaishoFrom_Day") < 10) then
			aglngTaishoFrom = aglngTaishoFrom & "/" & "0" & Request("TaishoFrom_Day")
		else
			aglngTaishoFrom = aglngTaishoFrom & "/" & Request("TaishoFrom_Day")
		end if
		'引継対象期間To					
		if (Request("TaishoTo_Month") < 10) then
			aglngTaishoTo = Request("TaishoTo_Year") & "/" & "0" & Request("TaishoTo_Month")
		else
			aglngTaishoTo = Request("TaishoTo_Year") & "/" & Request("TaishoTo_Month")
		end if
		if (Request("TaishoTo_Day") < 10) then
			aglngTaishoTo = aglngTaishoTo & "/" & "0" & Request("TaishoTo_Day")
		else
			aglngTaishoTo = aglngTaishoTo & "/" & Request("TaishoTo_Day")
		end if
	else
		'明細部表示件数
		aglngHyoujikensu = Request("hidHyoujikensu")	
		'引継対象期間From
		aglngTaishoFrom = Request("hidTaishoFrom")	
		'引継対象期間To
		aglngTaishoTo = Request("hidTaishoTo")	
	end if

	'SQL文作成
	xStr = " SELECT M_仕入先ｶﾚﾝﾀﾞ.仕入先CD "
	xStr = xStr & " ,M_仕入先ｶﾚﾝﾀﾞ.営業所CD, M_仕入先営業所.営業所略称 "
	xStr = xStr & " ,M_仕入先ｶﾚﾝﾀﾞ.店舗CD, M_店舗.店舗名称 "
	xStr = xStr & " ,M_仕入先ｶﾚﾝﾀﾞ.日付, M_仕入先ｶﾚﾝﾀﾞ.休日区分 "
	xStr = xStr & " ,M_仕入先ｶﾚﾝﾀﾞ.企業CD,M_企業.企業略称 "
	xStr = xStr & " ,M_仕入先ｶﾚﾝﾀﾞ.発注日, M_仕入先ｶﾚﾝﾀﾞ.納品日 "
	xStr = xStr & " ,M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD, M_仕入先配送パターン.配送パターン名称 "
	xStr = xStr & " FROM M_仕入先ｶﾚﾝﾀﾞ "
	xStr = xStr & " LEFT JOIN M_仕入先営業所 ON "
	xStr = xStr & " (M_仕入先ｶﾚﾝﾀﾞ.営業所CD = M_仕入先営業所.営業所CD) "
	xStr = xStr & " AND	(M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = M_仕入先営業所.仕入先CD) "
	xStr = xStr & " LEFT JOIN M_企業 ON "
	xStr = xStr & " (M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_企業.企業CD) "
	xStr = xStr & " LEFT JOIN M_店舗 ON "
	xStr = xStr & " (M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_店舗.企業CD) "
	xStr = xStr & " AND	(M_仕入先ｶﾚﾝﾀﾞ.店舗CD = M_店舗.店舗CD) "
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & " SELECT M_企業.企業CD, "
	xStr = xStr & " M_仕入先配送パターン.配送パターンCD, "
	xStr = xStr & " M_仕入先配送パターン.配送パターン名称 "
	xStr = xStr & " FROM M_仕入先配送パターン "
	xStr = xStr & " INNER JOIN M_企業 ON "
	xStr = xStr & " M_企業.企業CD = M_仕入先配送パターン.企業CD "
	xStr = xStr & " WHERE M_仕入先配送パターン.仕入先CD = " & aglngShiiresakiCd
	xStr = xStr & " UNION ( SELECT "
	xStr = xStr & " 企業CD, 0, '基本配送' "
	xStr = xStr & " FROM M_企業選択 "
	xStr = xStr & " WHERE M_企業選択.仕入先CD = " & aglngShiiresakiCd & ") "
	xStr = xStr & " UNION ( SELECT 企業CD, 99999, '全配送' "
	xStr = xStr & " FROM M_企業選択 "
	xStr = xStr & " WHERE M_企業選択.仕入先CD = " & aglngShiiresakiCd & ") "
	xStr = xStr & " UNION ( SELECT 0, 0, '基本配送' "
	xStr = xStr & " FROM M_企業選択 ) "
	xStr = xStr & " UNION ( SELECT 0, 99999, '全配送' "
	xStr = xStr & " FROM M_企業選択 ) ) AS M_仕入先配送パターン ON "
	xStr = xStr & " (M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_仕入先配送パターン.企業CD) "
	xStr = xStr & " AND (M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD = M_仕入先配送パターン.配送パターンCD) "
	xStr = xStr & " WHERE M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = " & aglngShiiresakiCd
	xStr = xStr & " AND M_仕入先ｶﾚﾝﾀﾞ.日付 >= '" & aglngTaishoFrom & "' "
	xStr = xStr & " AND M_仕入先ｶﾚﾝﾀﾞ.日付 <= '" & aglngTaishoTo & "' "
	If CStr(agstrKigyoCd_L) <> "0" Then
		' 企業CDが選択されているならば
		xStr = xStr & " AND M_仕入先ｶﾚﾝﾀﾞ.企業CD = " & agstrKigyoCd_L
	End If
	If CStr(agstrHaisoCd_L) <> "NOSELECT" Then
		' 配送パターンCDが選択されているならば
		xStr = xStr & " AND M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD = " & agstrHaisoCd_L
	End If
	xStr = xStr & " ORDER BY M_仕入先ｶﾚﾝﾀﾞ.営業所CD, "
	xStr = xStr & " M_仕入先ｶﾚﾝﾀﾞ.店舗CD, M_仕入先ｶﾚﾝﾀﾞ.企業CD "

	'検索開始レコード位置設定
	aglngRcdNum = clng(Request("hidRcdNumber"))
	
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),aglngHyoujikensu,aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 ※新規登録のみ可能
		aglngTotalData = 0 '検索データ総数設定
		call asNoneHTML
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 中本
'*            : 2005/07/21 Rev5.7.15 配送パターン追加対応 by 安倍
'************************************************************************
	'HTML作成
	%>
	<body onload="javascript:parent.fraCommand.asMKHTML_Nyuryoku();">
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
		<INPUT type="hidden" name="hidRecCnt" value="<%=ubound(agstrTblData,2)%>"> <%'表示行数%>
		<INPUT type="hidden" name="hidUpdCnt" value="0"> <%'更新行数%>
		<CENTER>
		<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=720>
			<TR>
				<TD width=20% >　</TD>
				<TD width=60% align=center>
	<% 
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	%>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" height='26px'>
						<TR>
							<TD width=25%><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
							<TD width=50%>
								<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
									   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
									   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
									   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
										<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height='26px'>
											<font color="white">件数：</font>
											<font color="white"><strong><% = aglngTotalData %></strong></font>
											<font color="white">
											件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
											</font>
										</td>
								</TABLE>	
							</TD>
							<TD width=25%>　</TD>
						</TR>
					</TABLE>
				</TD>		
				<TD width=20% align=right>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<TR><TD></TD></TR>
					</TABLE>
				</TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
	case BUTTON_BACK
	'最後のページのときの処理
		%>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" height='26px'>
						<TR>
							<TD  width=25% align=right>　
								<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" 
								onclick="frmIchiran.hidKensakuHoukou.value='2';afNextUpdateMsg();">
							</TD>
							<TD width=50% align=center>
								<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
									   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
									   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
									   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
										<TR>		
											<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height='26px'>
												<font color="white">件数：</font>
												<font color="white"><strong><% = aglngTotalData %></strong></font>
												<font color="white">
												件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
												</font>
											</td>
										</TR>
								</TABLE>	
							</TD>
							<TD width=25% align=left></TD>
						</TR>
					</TABLE>			
				</TD>		
				<TD width=20% align=right>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<TR><TD></TD></TR>
					</TABLE>
				</TD>
			</TR>
		</TABLE>
		</CENTER>
		<%
		'検索結果データ表示
		call asKekkaTbl
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" height='26px'>
						<TR>
							<TD  width=25% align=right>　
								<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
								onclick="frmIchiran.hidKensakuHoukou.value='2';afNextUpdateMsg();">
							</TD>
							<TD width=50% align=center>
								<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
									   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
									   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
									   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %> >
										<TR>		
											<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height='26px'>
												<font color="white">件数：</font>
												<font color="white"><strong><% = aglngTotalData %></strong></font>
												<font color="white">
												件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
												</font>
											</td>
										</TR>
								</TABLE>	
							</TD>
							<TD width=25% align=left>
								<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px"  
								onclick="frmIchiran.hidKensakuHoukou.value='1';afNextUpdateMsg();">
							</TD>
						</TR>
					</TABLE>			
				</TD>		
				<TD width=20% align=right>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<TR><TD></TD></TR>
					</TABLE>
				</TD>
			</TR>
		</TABLE>
		</CENTER>
<%
		'検索結果データ表示
		call asKekkaTbl
	case BUTTON_NEXT
	'最初のページのときの処理
		%>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" height='26px'>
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
											<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height='26px'>
												<font color="white">件数：</font>
												<font color="white"><strong><% = aglngTotalData %></strong></font>
												<font color="white">
												件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
												</font>
											</td>
										</TR>
								</TABLE>	
							</TD>
							<TD width=25% align=left>
								<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px"  
								onclick="frmIchiran.hidKensakuHoukou.value='1';afNextUpdateMsg();">
							</TD>
						</TR>
					</TABLE>			
				</TD>		
				<TD width=20% align=right>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<TR><TD></TD></TR>
					</TABLE>
				</TD>
			</TR>
		</TABLE>
		</CENTER>
	<%
		'検索結果データ表示
		call asKekkaTbl
	end select
%>
		<input type="hidden" name="hidKensakuHoukou" >
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
		<input type="hidden" name="hidHyoujikensu" value="<% = aglngHyoujikensu %>">
		<input type="hidden" name="hidTaishoFrom" value="<% = aglngTaishoFrom %>">
		<input type="hidden" name="hidTaishoTo" value="<% = aglngTaishoTo %>">
		<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">
		<INPUT type="hidden" name="hidUpFlg" value='0'>
		<input type="hidden" name="selHaiso_L" value="<% = agstrHaisoCd_L %>">
		<input type="hidden" name="selKigyoList_L" value="<% = agstrKigyoCd_L %>">
	</form>
<%
		'入力部用Form作成
		call asMKHTML_Syusei()
%>	
	
	</body>
	</html>
<%
end sub
%>

<%
Sub asMKHTML_Syusei()
%>
	<form action="nyuryoku.asp" method="post" name="frmSyusei" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidUpdPhase">
		<input type="hidden" name="hidShiiresakiCd">
		<input type="hidden" name="hidEigyoshoCd">
		<input type="hidden" name="hidEigoshoNm">
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidHiduke">
		<input type="hidden" name="hidKyujituKbn">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="hidKigyoNm">
		<input type="hidden" name="hidHacchu">
		<input type="hidden" name="hidNouhin">
		<input type="hidden" name="hidIndex">
		<input type="hidden" name="hidHyoujikensu" value="<% = aglngHyoujikensu %>">
		<input type="hidden" name="hidTaishoFrom" value="<% = aglngTaishoFrom %>">
		<input type="hidden" name="hidTaishoTo" value="<% = aglngTaishoTo %>">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidHaisoCd" value="<% = agstrHaisoCd_N %>">
		<input type="hidden" name="hidHaisoNm">
		<input type="hidden" name="selHaiso_L" value="<% = agstrHaisoCd_L %>">
		<input type="hidden" name="selKigyoList_L" value="<% = agstrKigyoCd_L %>"> 
	</form>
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
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 中本
'*            : 2005/07/20 Rev5.7.15 配送パターン追加対応 by 安倍
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim apstrEigyoshoNm		'営業所名
	Dim apstrKigyoNm		'企業名	
	Dim apstrTenpoNm		'店舗名
%>
	<table WIDTH="720px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td noWrap width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">営業所名</font></td>
			<td noWrap width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">日付(納品日)</font></td>
			<td noWrap width="60px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">休日区分</font></td>
			<td noWrap width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">企業名</font></td>
			<td noWrap width="140px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">店舗名</font></td>
			<td noWrap width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">発注日</font></td>
			<td noWrap width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">配送パターン名</font></td>
			<!--<td noWrap width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">納品日</font></td>-->
		</tr>
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
			<tr id="trDataRow<%=aplngIdx %>">
				<INPUT type="hidden" name="hidUpdPhase<%=aplngIdx %>" value='0'> <%'更新フェイズ%>
				<INPUT type="hidden" name="hidEigyoshoCd<%=aplngIdx %>" value='<%= cfSetSpace(agstrTblData(COL_EIGYOCD,aplngIdx))%>' >	<%'営業所コード%>
				<% if cint(cfSetSpace(agstrTblData(COL_EIGYOCD,aplngIdx))) = 0 and cint(cfSetSpace(agstrTblData(COL_TENPOCD,aplngIdx))) = 0 then  
					  apstrEigyoshoNm = "全営業所"
				   else
					  apstrEigyoshoNm = cfSetSpace(agstrTblData(COL_EIGYONM,aplngIdx))
				   end if %>
				<td noWrap ALIGN="left">
					<font id="fntEigyoshoNm<%=aplngIdx %>"><% = apstrEigyoshoNm %></font>
					<INPUT type="hidden" name="hidEigyoshoNm<%=aplngIdx %>" value="<%= apstrEigyoshoNm %>">
				</td>

				<td noWrap ALIGN="center">
					<A href="javascript:document.frmSyusei.hidPhase.value=1;
					 document.frmSyusei.hidUpdPhase.value=frmIchiran.hidUpdPhase<%=aplngIdx%>.value;
					 document.frmSyusei.hidShiiresakiCd.value=frmIchiran.hidShiiresakiCd.value;
					 document.frmSyusei.hidEigyoshoCd.value=frmIchiran.hidEigyoshoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidEigoshoNm.value=frmIchiran.hidEigyoshoNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidTenpoCd.value=frmIchiran.hidTenpoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidTenpoNm.value=frmIchiran.hidTenpoNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidHiduke.value=frmIchiran.hidHiduke<%=aplngIdx%>.value;
					 document.frmSyusei.hidKyujituKbn.value=frmIchiran.hidKyujituKbn<%=aplngIdx%>.value;
					 document.frmSyusei.hidKigyoCd.value=frmIchiran.hidKigyoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidKigyoNm.value=frmIchiran.hidKigyoNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidHacchu.value=frmIchiran.hidHacchu<%=aplngIdx%>.value;
					 document.frmSyusei.hidNouhin.value=frmIchiran.hidNouhin<%=aplngIdx%>.value;
					 document.frmSyusei.hidIndex.value=<%=aplngIdx%>;
					 document.frmSyusei.hidHaisoCd.value=frmIchiran.hidHaisoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidHaisoNm.value=frmIchiran.hidHaisoNm<%=aplngIdx%>.value;
					 frmSyusei.submit();">
					<font id="fntHiduke<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_HIDUKE,aplngIdx)) %></font>
					</A>				
					<INPUT type="hidden" name="hidHiduke<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_HIDUKE,aplngIdx))%>">
				</td>
				<td noWrap ALIGN="center">
<%					if cint(agstrTblData(COL_KYUKBN,aplngIdx)) = 0 then%>				
						<font id="fntKyujituKbnNm<%=aplngIdx %>">休日</font>
<%					else%>
						<font id="fntKyujituKbnNm<%=aplngIdx %>">配送</font>
<%					end if%>
					<INPUT type="hidden" name="hidKyujituKbn<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_KYUKBN,aplngIdx))%>">
				</td>
				
				<td noWrap ALIGN="Left">
<%				    if cfSetSpace(agstrTblData(COL_KIGYOCD,aplngIdx)) = "0" and cint(agstrTblData(COL_KYUKBN,aplngIdx)) = 1 then  
						apstrKigyoNm = "全企業"
				    else
						apstrKigyoNm = cfSetSpace(agstrTblData(COL_KIGYONM,aplngIdx))
					end if%>
					<font id="fntKigyoNm<%=aplngIdx %>"><%=apstrKigyoNm%></font>
					<INPUT type="hidden" name="hidKigyoNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_KIGYONM,aplngIdx))%>">
					<INPUT type="hidden" name="hidKigyoCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_KIGYOCD,aplngIdx))%>">
				</td>
				<td noWrap ALIGN="left">
					<font id="fntTenpoNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(COL_TENPONM,aplngIdx)) %></font>
					<INPUT type="hidden" name="hidTenpoNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_TENPONM,aplngIdx)) %>">
					<INPUT type="hidden" name="hidTenpoCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_TENPOCD,aplngIdx))%>">
				</td>

				<td noWrap ALIGN="center">
					<font id="fntHacchu<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_HACCHUBI,aplngIdx)) %></font>
					<INPUT type="hidden" name="hidHacchu<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_HACCHUBI,aplngIdx))%>">
					<INPUT type="hidden" name="hidNouhin<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_NOHINBI,aplngIdx))%>">
				</td>
				<td nowrap align="left">
					<font id="fntHaisoNm<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_HAISO_NAME,aplngIdx)) %></font>
					<INPUT type="hidden" name="hidHaisoNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_HAISO_NAME,aplngIdx)) %>">
					<INPUT type="hidden" name="hidHaisoCd<%=aplngIdx %>" value="<%= cfSetZero(agstrTblData(COL_HAISO_CD,aplngIdx)) %>">
				</td>
				<!--<td noWrap ALIGN="center">
					<font id="fntNouhin<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_NOHINBI,aplngIdx)) %></font>
				</td>-->
			</tr>
<%		next%>
	</table>
<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<body onload="afRedraw_fraUpdate();"> 
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください<strong></font>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asNoneHTML()
'************************************************************************
'*  関数名　　: Sub asNoneHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/31 Ver 001 版数を001とする  by 中本
'*            : 2005/07/20 Rev5.7.20 配送パターン追加対応 by 安倍
'************************************************************************
%>
	<body onload="javascript:parent.fraCommand.asMKHTML_Nyuryoku();">
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
		<INPUT type="hidden" name="hidRecCnt" value="-1"> <%'表示行数%>
		<INPUT type="hidden" name="hidUpdCnt" value="0"> <%'更新行数%>
		<CENTER>
		<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=720>
			<TR>
				<TD width=20% >　</TD>
				<TD width=60% align=center>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" height='26px'>
						<TR>
							<TD width=25%><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
							<TD width=50%>
								<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
									   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
									   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
									   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
										<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height='26px'>
											<font color="white">件数：</font>
											<font color="white"><strong><% = aglngTotalData %></strong></font>
											<font color="white">
											件
											</font>
										</td>
								</TABLE>	
							</TD>
							<TD width=25%>　</TD>
						</TR>
					</TABLE>
				</TD>		
				<TD width=20% align=right>
					<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<TR><TD></TD></TR>
					</TABLE>
				</TD>
			</TR>
		</TABLE>
		<table WIDTH="720px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td noWrap width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">営業所名</font></td>
				<td noWrap width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">日付(納品日)</font></td>
				<td noWrap width="60px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">休日区分</font></td>
				<td noWrap width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">企業名</font></td>
				<td noWrap width="140px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">店舗名</font></td>
				<td noWrap width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">発注日</font></td>
				<td noWrap width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">配送パターン名</font></td>
<!--				<td noWrap width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">納品日</font></td>
-->			</tr>
		</TABLE>
		<input type="hidden" name="hidKensakuHoukou" >
		<input type="hidden" name="hidRcdNumber">
		<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
		<input type="hidden" name="hidHyoujikensu" value="<% = aglngHyoujikensu %>">
		<input type="hidden" name="hidTaishoFrom" value="<% = aglngTaishoFrom %>">
		<input type="hidden" name="hidTaishoTo" value="<% = aglngTaishoTo %>">
		<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">
		<INPUT type="hidden" name="hidUpFlg" value="0">
		<input type="hidden" name="selKigyoList_L" value="<% = agstrKigyoCd_L %>">
		<input type="hidden" name="selHaiso_L" value="<% = agstrHaisoCd_L %>">
	</form>
<%
		'入力部用Form作成
		call asMKHTML_Syusei()
%>

	</body>
	</html>
<%
end sub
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 中本
'*            : 2005/07/20 Rev5.7.15 配送パターン追加対応
'************************************************************************
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apstrMeisaiData		'更新内容


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	agintUpdPhase = Request("hidUpdPhase")
	'登録時
	if agintUpdPhase = "1" then 
		agstrEigyoCd = right("00000000" & Request("selEigyoshoList"),8)
		agstrTenpoCd = right("00000000" & Request("selTenpo"),4)
		agstrHiduke = Request("selHiduke_Year") & "/" & right("00" & Request("selHiduke_Month"),2) & "/" & right("00" & Request("selHiduke_Day"),2)
		agintKyujituKbn = Request("selKyujituKbnList")
'		if agintKyujituKbn = "0" then	'休日区分が0(:休日)の場合は企業CDを登録しない
'			agstrKigyoCd = "00000000"		
'		else
			agstrKigyoCd = right("00000000" & Request("selKigyoList_N"),8)
'		end if
	else
	'更新・削除時	
		agstrEigyoCd = right("00000000" & Request("hidEigyoshoCd"),8)
		agstrTenpoCd = right("0000" & Request("hidTenpoCd"),4)
		agstrHiduke = Request("hidHiduke")
		agintKyujituKbn = Request("hidKyujituKbn")
		agstrKigyoCd = right("00000000" & Request("hidKigyoCd"),8)
	end if
	
	if agintKyujituKbn = "0" then
	'休日
		agstrHacchubi = ""	
		agstrNohinbi = ""
	else
	'配送
		agstrHacchubi = Request("selHacchu_Year") & "/" & right("00" & Request("selHacchu_Month"),2) & "/" & right("00" & Request("selHacchu_Day"),2)
		agstrNohinbi = agstrHiduke
	end if
	'明細データセット（更新フェイズ・営業所CD・日付・休日区分・企業CD・店舗CD・発注日・納品日） 
	apstrMeisaiData = agintUpdPhase & _
					  agstrEigyoCd & _
					  agstrHiduke & _
					  agintKyujituKbn & _
					  agstrKigyoCd & _
					  agstrTenpoCd & _
					  agstrHacchubi & _
					  agstrNohinbi

	' 配送パターンCDを設定
	if agintUpdPhase = "1" then 
		' 登録時
		agstrHaisoCd_N = Request("selHaiso_N")
	Else
		' 更新/削除時
		agstrHaisoCd_N = Request("hidHaisoCd")
	End If
	
	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'M_仕入先ｶﾚﾝﾀﾞ更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_仕入先ｶﾚﾝﾀﾞ更新_締時間"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)										'結果戻り値
		.Parameters.Append .CreateParameter("ShiiresakiCd",3,1,,aglngShiiresakiCd)		'仕入先CD
		.Parameters.Append .CreateParameter("MeisaiData",200,1,1200,apstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
		' 配送パターンCD
		.Parameters.Append .CreateParameter("HaisoPatternCd",3,1,,agstrHaisoCd_N)
		
		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
		objConn.BeginTrans			
		'実行
		.Execute
		
		If .Parameters("Return_Value").Value = 0 and Err.number = 0 Then
			objConn.CommitTrans		'ｺﾐｯﾄ
		Else
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call asUpdErrorHTML(.Parameters("Return_Value").Value)
			exit function
		End If

	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase

	afUpdate=true
	
end function
%>

<%
Sub asUpdErrorHTML(apErrorCd)
'************************************************************************
'*  関数名　　: Sub asUpdErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新終了時のHTML文作成
'*  引数　　　: apErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrErrorMsg			'エラーメッセージ

	'HTML作成
	%>
	<BODY onload="afRedraw_fraUpdate();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
<%	select case apErrorCd%>
<%	case 10 'M_仕入先ｶﾚﾝﾀﾞ追加失敗%>
			<font color="red"><strong>データの追加に失敗しました</strong></font>
<%	case 20 'M_仕入先ｶﾚﾝﾀﾞ更新失敗%>
			<font color="red"><strong>データの更新に失敗しました</strong></font>
<%	case 30 'M_仕入先ｶﾚﾝﾀﾞ削除失敗%>
			<font color="red"><strong>データの削除に失敗しました</strong></font>
<%	case 100 '仕入先マスタにデータナシ%>
			<font color="red"><strong>仕入先マスタに必要なデータが存在しませんでした</strong></font>
<%	case 200 '営業所マスタにデータなし%>
			<font color="red"><strong>営業所マスタに必要なデータが存在しませんでした</strong></font>
<%	case 300 '更新データが未存在%>
			<font color="red"><strong>他ユーザーにより仕入先カレンダマスタのデータが削除されています</strong></font>
<%	case 400 '登録データが既に存在%>
			<font color="red"><strong>他ユーザーにより仕入先カレンダマスタに既にデータが登録されています</strong></font>
<%	case 500 '企業選択マスタにデータなし%>
			<font color="red"><strong>企業選択マスタに必要なデータが存在しませんでした</strong></font>
<%	case 600 '企業選択マスタにデータなし%>
			<font color="red"><strong><%=agstrHiduke%> は、各営業所または全営業所で登録済みです</strong></font>
<%	case 700 '企業選択マスタにデータなし%>
			<font color="red"><strong><%=agstrHiduke%> は、営業所CD「<%=Request("selEigyoshoList")%>」または全営業所で登録済みです</strong></font>
<%	case else 'データベースエラー%>
			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>
<%	end select%>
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
