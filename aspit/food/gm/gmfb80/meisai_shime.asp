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
'*  ﾌｧｲﾙ名		    : meisai_shime.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴        : 2005/03/03 Ver 001 版数を001とする  by 元野
'*                  : Rev 22.1.12 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************

	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	
	dim agstrUserId					'引継ﾕｰｻﾞID
	
	Dim aglngTotalData				'検索データ総数
	Dim aglngHyoujikensu			'明細部に表示件数
	Dim aglngTaishoFrom				'引継対象期間From
	Dim aglngTaishoTo				'引継対象期間To
	Dim agstrCenterCd				'引継配送センター
	Dim agstrPatternCd				'引継配送パターン
	
	'取得データ列インデックス
	Const COL_KIGYOCD = 0			'企業CD
	Const COL_CENTERCD = 1			'配送部門CD
	Const COL_CENTERNM = 2			'配送部門名称
	Const COL_PATTERNCD = 3			'配送ﾊﾟﾀｰﾝCD
	Const COL_PATTERNNM = 4			'配送ﾊﾟﾀｰﾝ名称
	Const COL_TIKUCD = 5			'地区CD
	Const COL_TIKUNM = 6			'地区名称
	Const COL_TENPOCD = 7			'店舗CD
	Const COL_TENPONM = 8			'店舗名称
	Const COL_SHIMETIME = 9			'発注時間
	Const COL_TODAYSHIMETIME = 10	'発注時間
	Const COL_HACCHUBI = 11			'発注日
	
	DIm agintUpdPhase				'更新ﾌﾗｸﾞ
	Dim agintTiku					'地区ﾃﾞｰﾀ
	Dim agintTenpo					'店舗ﾃﾞｰﾀ
	Dim aglngKigyoCd				'引継企業CD
	Dim agstrHacchu					'発注日
	Dim agstrShimeTime				'発注時間
	Dim agstrTodayShimeTime			'発注時間
	Dim agintTodayUpdFlg			'当日分更新ﾌﾗｸﾞ
	Dim agstrKirikaeTime			'発注日切替時間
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
// ボタン有効化
function asEnableButtons() {
    parent.fraCommand.asEnableButtons();
}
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

-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd	 = ccur(Session("wk_ComCD"))	'引継業者CD
	agstrUserId		 = Session("LogonID")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpdPhase	 = Request("hidUpdPhase")
	
	agstrCenterCd	 = Request("selCenterList")
	agstrPatternCd	 = Request("selPatternList")
	agintTiku        = Request("selTiku")
	agintTenpo       = Request("selTenpo")
	agstrHacchu		 = Request("hidHacchu")					'発注日
	agstrShimeTime		= Request("hidShimeTime")			'通常発注締時間
	agstrTodayShimeTime	= Request("hidTodayShimeTime")		'当日発注締時間
	agstrKirikaeTime	= Request("hidKirikaeTime")			'発注日切替時間

	call asMeisaiHTML	'明細表示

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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	
	dim apWhere	'Where条件
	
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
	xStr = "SELECT"
	xStr = xStr & " A_発注締時間.企業CD,"
	xStr = xStr & " A_発注締時間.配送部門CD,"
	xStr = xStr & " 配送C.店舗名称,"
	xStr = xStr & " A_発注締時間.配送ﾊﾟﾀｰﾝCD,"
	xStr = xStr & " Case When A_発注締時間.配送ﾊﾟﾀｰﾝCD='0' Then '基本配送' else Case When A_発注締時間.配送ﾊﾟﾀｰﾝCD=99999 Then '全配送' else M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 end end,"
	xStr = xStr & " A_発注締時間.地区CD,"
	xStr = xStr & " M_地区.地区名称,"
	xStr = xStr & " A_発注締時間.店舗CD,"
	xStr = xStr & " M_店舗.店舗名称,"
	xStr = xStr & " MAX(A_発注締時間.通常発注締時間) as 通常発注締時間,"
	xStr = xStr & " MAX(A_発注締時間.当日発注締時間) as 当日発注締時間,"
	xStr = xStr & " A_発注締時間.発注日"
	xStr = xStr & " FROM (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,"
	xStr = xStr & "              地区CD,店舗CD,発注曜日,発注日,"
	xStr = xStr & "              CASE WHEN 当日納品区分=0 THEN 発注締時間 END as 通常発注締時間,"
	xStr = xStr & "              CASE WHEN 当日納品区分=1 THEN 発注締時間 END as 当日発注締時間"
	xStr = xStr & "         FROM M_発注締時間配送"
	xStr = xStr & "        WHERE 企業CD=" & aglngKigyoCd & " AND 配送部門CD=" & agstrCenterCd & " AND 発注曜日=0"
	If Cstr(agstrPatternCd)<>"NOSELECT" Then
		xStr = xStr & "   AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
	End If
	xStr = xStr & "          AND 発注日>='" & aglngTaishoFrom & "' AND 発注日<='" & aglngTaishoTo & "'"
	xStr = xStr & " ) as A_発注締時間"
	xStr = xStr & "    LEFT JOIN M_地区 ON A_発注締時間.地区CD=M_地区.地区CD AND A_発注締時間.企業CD=M_地区.企業CD"
	xStr = xStr & "    LEFT JOIN (SELECT M_配送ﾊﾟﾀｰﾝ.企業CD,M_配送ﾊﾟﾀｰﾝ.配送部門CD,"
	xStr = xStr & "                      M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
	xStr = xStr & "                 FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & "                WHERE 企業CD=" & aglngKigyoCd & " AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & agstrCenterCd
	xStr = xStr & "        UNION  SELECT " & aglngKigyoCd & " 企業CD," & agstrCenterCd & " 配送部門CD,"
	xStr = xStr & "                      0 配送ﾊﾟﾀｰﾝCD,'基本配送' 配送ﾊﾟﾀｰﾝ名称"
	xStr = xStr & "                 FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & "                WHERE 企業CD=" & aglngKigyoCd & " AND 配送部門CD=" & agstrCenterCd
	xStr = xStr & "        UNION  SELECT " & aglngKigyoCd & " 企業CD," & agstrCenterCd & " 配送部門CD,"
	xStr = xStr & "                      99999 配送ﾊﾟﾀｰﾝCD,'全配送' 配送ﾊﾟﾀｰﾝ名称"
	xStr = xStr & "                 FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & "                WHERE 企業CD=" & aglngKigyoCd & " AND 配送部門CD=" & agstrCenterCd
	xStr = xStr & " ) as M_配送ﾊﾟﾀｰﾝ ON A_発注締時間.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD AND A_発注締時間.配送部門CD=M_配送ﾊﾟﾀｰﾝ.配送部門CD AND A_発注締時間.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "    LEFT JOIN M_店舗 配送C ON A_発注締時間.配送部門CD = 配送C.店舗CD AND A_発注締時間.企業CD = 配送C.企業CD"
	xStr = xStr & "    LEFT JOIN M_店舗 ON A_発注締時間.店舗CD=M_店舗.店舗CD AND A_発注締時間.企業CD=M_店舗.企業CD"
	xStr = xStr & " GROUP BY A_発注締時間.企業CD,A_発注締時間.配送部門CD,配送C.店舗名称,"
	xStr = xStr & "          A_発注締時間.配送ﾊﾟﾀｰﾝCD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称,"
	xStr = xStr & "          A_発注締時間.地区CD,M_地区.地区名称,"
	xStr = xStr & "          A_発注締時間.店舗CD,M_店舗.店舗名称,A_発注締時間.発注日"
			
	'検索開始レコード位置設定
	aglngRcdNum = clng(Request("hidRcdNumber"))
	
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),aglngHyoujikensu,aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agblnResultFlg
	case SQL_DATA_NONE	'データ無し処理 
		call asMessageHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG'エラー
		call asMessageHTML(SQL_NG)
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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	'HTML作成
	%>
	<body >
	<form action="meisai_shime.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidRecCnt" value="<%=ubound(agstrTblData,2)%>"> <%'表示行数%>
		<input type="hidden" name="hidUpdCnt" value="0"> <%'更新行数%>
		<center>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<tr>
				<td width="20%">　</td>
				<td width="60%" align="center">
	<% 
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	%>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
						<tr>
							<td width="25%"><label style="WIDTH: 75px" width="75"></label></td>
							<td width="50%">
								<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height="26px">
											<font color="white">件数：</font>
											<font color="white"><strong><% = aglngTotalData %></strong></font>
											<font color="white">
											件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
											</font>
										</td>
								</table>	
							</td>
							<td width="25%">　</td>
						</tr>
					</table>
				</td>		
				<td width="20%" align="right">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<tr><td></td></tr>
					</table>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
	case BUTTON_BACK
	'最後のページのときの処理
		%>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
						<tr>
							<td width="30%" align="right">　
								<input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" onclick="frmIchiran.hidKensakuHoukou.value='2';afNextUpdateMsg();">
							</td>
							<td width="40%" align="center">
								<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>		
											<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height="26px">
												<font color="white">件数：</font>
												<font color="white"><strong><% = aglngTotalData %></strong></font>
												<font color="white">
												件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
												</font>
											</td>
										</tr>
								</table>	
							</td>
							<td width="30%" align="left"></td>
						</tr>
					</table>			
				</td>		
				<td width="20%" align="right">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<tr><td></td></tr>
					</table>
				</td>
			</tr>
		</table>
		</center>
		<%
		'検索結果データ表示
		call asKekkaTbl
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
						<tr>
							<td width="25%" align="right">　
								<input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75" onclick="frmIchiran.hidKensakuHoukou.value='2';afNextUpdateMsg();">
							</td>
							<td width="50%" align="center">
								<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>		
											<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height="26px">
												<font color="white">件数：</font>
												<font color="white"><strong><% = aglngTotalData %></strong></font>
												<font color="white">
												件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
												</font>
											</td>
										</tr>
								</table>	
							</td>
							<td width="25%" align="left">
								<input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" onclick="frmIchiran.hidKensakuHoukou.value='1';afNextUpdateMsg();">
							</td>
						</tr>
					</table>			
				</td>		
				<td width="20%" align="right">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<tr><td></td></tr>
					</table>
				</td>
			</tr>
		</table>
		</center>
<%
		'検索結果データ表示
		call asKekkaTbl
	case BUTTON_NEXT
	'最初のページのときの処理
		%>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
						<tr>
							<td width="25%" align="right">　
								<label style="WIDTH: 75px" width="75">
								</label>
							</td>
							<td width="50%" align="center">
								<table width="200" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>		
											<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" height="26px">
												<font color="white">件数：</font>
												<font color="white"><strong><% = aglngTotalData %></strong></font>
												<font color="white">
												件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
												</font>
											</td>
										</tr>
								</table>	
							</td>
							<td width="25%" align="left">
								<input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" onclick="frmIchiran.hidKensakuHoukou.value='1';afNextUpdateMsg();">
							</td>
						</tr>
					</table>			
				</td>		
				<td width="20%" align="right">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<tr><td></td></tr>
					</table>
				</td>
			</tr>
		</table>
		</center>
	<%
		'検索結果データ表示
		call asKekkaTbl
	end select
%>
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
		<input type="hidden" name="hidHyoujikensu" value="<% = aglngHyoujikensu %>">
		<input type="hidden" name="hidTaishoFrom" value="<% = aglngTaishoFrom %>">
		<input type="hidden" name="hidTaishoTo" value="<% = aglngTaishoTo %>">
		<input type="hidden" name="selCenterList" value="<% = agstrCenterCd %>">
		<input type="hidden" name="selPatternList" value="<% = agstrPatternCd %>">
		<input type="hidden" name="hidUpFlg" value="0">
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
	<form action="nyuryoku_shime.asp" method="post" name="frmSyusei" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidUpdPhase">
		<input type="hidden" name="hidCenterNm">
		<input type="hidden" name="hidPatternNm">
		<input type="hidden" name="hidTIKUCd">
		<input type="hidden" name="hidTIKUNm">
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidShimeTime">
		<input type="hidden" name="hidTodayShimeTime">
		<input type="hidden" name="hidHacchu">
		<input type="hidden" name="hidIndex">
		<input type="hidden" name="hidHyoujikensu" value="<% = aglngHyoujikensu %>">
		<input type="hidden" name="hidTaishoFrom" value="<% = aglngTaishoFrom %>">
		<input type="hidden" name="hidTaishoTo" value="<% = aglngTaishoTo %>">
		<input type="hidden" name="selCenterList" value="<% = agstrCenterCd %>">
		<input type="hidden" name="selPatternList" >
		<input type="hidden" name="hidKensakuHoukou" value="0">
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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim apstrEigyoshoNm		'営業所名
	Dim apstrKigyoNm		'企業名	
	Dim apstrTenpoNm		'店舗名
	Dim apstrColor			'列カラー

%>
<script language="javascript">
<!--
    asEnableButtons();
    //-->
</script>
	<table WIDTH="600px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td noWrap width="10%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">ﾊﾟﾀｰﾝ名</font></td>
			<td noWrap width="10%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">地区名</font></td>
			<td noWrap width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">店舗名</font></td>
			<td noWrap width="15%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">発注日</font></td>
			<td noWrap width="10%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">通常締時間</font></td>
			<td noWrap width="10%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">当日締時間</font></td>
		</tr>
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
			<tr id="trDataRow<%=aplngIdx %>">
				<%'更新フェイズ%>
				<input type="hidden" name="hidUpdPhase<%=aplngIdx %>" value="0"> 
				<%'配送ｾﾝﾀｰ%>
				<input type="hidden" name="hidCenterCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_CENTERCD,aplngIdx))%>">
				<input type="hidden" name="hidCenterNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_CENTERNM,aplngIdx))%>">
				<%'ﾊﾟﾀｰﾝ%>
				<td noWrap ALIGN="Left"><% = agstrTblData(COL_PATTERNNM,aplngIdx) %>
					<input type="hidden" name="hidPatternCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_PATTERNCD,aplngIdx))%>">
					<input type="hidden" name="hidPatternNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_PATTERNNM,aplngIdx))%>">
				</td>
				<%'地区%>
				<td noWrap ALIGN="Left"><% = agstrTblData(COL_TIKUNM,aplngIdx) %>
					<input type="hidden" name="hidTIKUCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_TIKUCD,aplngIdx))%>">
					<input type="hidden" name="hidTIKUNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_TIKUNM,aplngIdx))%>">
				</td>
				<%'店舗%>
				<td noWrap ALIGN="Left"><% = cfSetSpace(agstrTblData(COL_TENPONM,aplngIdx)) %>
					<input type="hidden" name="hidTenpoCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_TENPOCD,aplngIdx))%>">
					<input type="hidden" name="hidTenpoNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_TENPONM,aplngIdx)) %>">
				</td>
				<%'日付(発注日)%>
				<td noWrap ALIGN="center">
					<a href="javascript:document.frmSyusei.hidPhase.value=1;
					 document.frmSyusei.hidUpdPhase.value=frmIchiran.hidUpdPhase<%=aplngIdx%>.value;
					 document.frmSyusei.hidCenterNm.value=frmIchiran.hidCenterNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidPatternNm.value=frmIchiran.hidPatternNm<%=aplngIdx%>.value;
					 document.frmSyusei.selPatternList.value=frmIchiran.hidPatternCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidTIKUCd.value=frmIchiran.hidTIKUCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidTIKUNm.value=frmIchiran.hidTIKUNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidTenpoCd.value=frmIchiran.hidTenpoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidTenpoNm.value=frmIchiran.hidTenpoNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidShimeTime.value=frmIchiran.hidShimeTime<%=aplngIdx%>.value;
					 document.frmSyusei.hidTodayShimeTime.value=frmIchiran.hidTodayShimeTime<%=aplngIdx%>.value;
					 document.frmSyusei.hidHacchu.value=frmIchiran.hidHacchu<%=aplngIdx%>.value;
					 document.frmSyusei.hidIndex.value=<%=aplngIdx%>;
					 frmSyusei.submit();">
					<font id="fntHiduke<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_HACCHUBI,aplngIdx)) %></font>
					</a>				
					<input type="hidden" name="hidHacchu<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(COL_HACCHUBI,aplngIdx))%>">
				</td>
				<%'締時間(通常)%>
				<td noWrap ALIGN="center">
					<font id="fntShimeTime<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_SHIMETIME,aplngIdx))%></font>
					<input type="hidden" name="hidShimeTime<%=aplngIdx %>" value="<%= agstrTblData(COL_SHIMETIME,aplngIdx)%>">
				</td>
				<%'締時間(当日)%>
				<td noWrap ALIGN="center">
					<font id="fntTodayShimeTime<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(COL_TODAYSHIMETIME,aplngIdx))%></font>
					<input type="hidden" name="hidTodayShimeTime<%=aplngIdx %>" value="<%= agstrTblData(COL_TODAYSHIMETIME,aplngIdx)%>">
				</td>
			</tr>
<%		next%>
	</table>
<%
end sub
%>

<%
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 1
			apstrMsg = "登録が完了しました"
		case 2
			apstrMsg = "削除が完了しました"
		case 3
			apstrMsg = "更新が完了しました"
		case 4
			apstrMsg = "既に登録されています"
		case 5
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 6
			apstrMsg = "当日締時間の設定はできません"
		case 7
			apstrMsg = "当日締時間は、通常締時間より早い時間を設定してください"
		case SQL_DATA_NONE
			apstrMsg = "検索データがありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
%>
<script language="javascript">
<!--
    asEnableButtons();
    //-->
</script>
<%
%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
