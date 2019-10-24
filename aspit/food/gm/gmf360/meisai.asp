<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 中本
'************************************************************************
'************************************************************************
' INCLUDE 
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

//明細追加(画面)
var agstrMkHtml = new Array();
var aglngCnt = -1;

function afAddMeisai(aplngShiiresakiCd,aplngEigyoCd,apstrEigyoNm,apHiduke,apKyujituKbn,apKigyoCd,apKigyoNm,apHacchu,apNouhin)
{
	var htmlstr;
	var aplngIdx;
	var apstrTotalHtml = "";
	
	var aplngNewRecCnt = eval(parent.fraMeisai.document.frmIchiran.hidRecCnt.value) + 1;
	aglngCnt = aglngCnt + 1;
	
	//休日か配送か
	if (apKyujituKbn == 0){
		var apKyujitu = "休日";
	}else{
		var apKyujitu = "配送";
	}	

	htmlstr = "<TABLE WIDTH='800px' height='26px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' ";
	htmlstr = htmlstr + "bgcolor='<% = MASTER_TABLE_FIELD %>' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	htmlstr = htmlstr + "<tr id='trDataRow" + aplngNewRecCnt + "'>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidAddRowNo" + aplngNewRecCnt + "' value='" + aglngCnt + "'>";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + aplngNewRecCnt + "' value='1'>";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidEigyoshoCd" + aplngNewRecCnt + "' value='" + aplngEigyoCd + "'>";
	htmlstr = htmlstr + "<td noWrap width='250px' ALIGN='left'>";
	htmlstr = htmlstr + "<font id='fntEigyoshoNm" + aplngNewRecCnt + "'>" + apstrEigyoNm + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidEigyoshoNm" + aplngNewRecCnt + "' value='" + apstrEigyoNm + "'></td>";
	htmlstr = htmlstr + "<td noWrap width='100px' ALIGN='center'>";

	htmlstr = htmlstr + "<A href='javascript:document.frmSyusei.hidPhase.value=1;";
	htmlstr = htmlstr + "document.frmSyusei.hidUpdPhase.value=frmIchiran.hidUpdPhase" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidShiiresakiCd.value=frmIchiran.hidShiiresakiCd.value;";
	htmlstr = htmlstr + "document.frmSyusei.hidEigyoshoCd.value=frmIchiran.hidEigyoshoCd" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidEigoshoNm.value=frmIchiran.hidEigyoshoNm" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidHiduke.value=frmIchiran.hidHiduke" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidKyujituKbn.value=frmIchiran.hidKyujituKbn" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidKigyoCd.value=frmIchiran.hidKigyoCd" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidKigyoNm.value=frmIchiran.hidKigyoNm" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidHacchu.value=frmIchiran.hidHacchu" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidNouhin.value=frmIchiran.hidNouhin" + aplngNewRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidIndex.value=" + aplngNewRecCnt + ";";
	htmlstr = htmlstr + "frmSyusei.submit();'>";

	htmlstr = htmlstr + "<font id='fntHiduke" + aplngNewRecCnt + "'>" + apHiduke + "</font></A>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidHiduke" + aplngNewRecCnt + "' value='" + apHiduke + "'></td>";	

	htmlstr = htmlstr + "<td noWrap width='70px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntKyujituKbnNm" + aplngNewRecCnt + "'>" + apKyujitu + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidKyujituKbn" + aplngNewRecCnt + "' value='" + apKyujituKbn + "'></td>";	

	htmlstr = htmlstr + "<td noWrap width='180px' ALIGN='Left'>";
	htmlstr = htmlstr + "<font id='fntKigyoNm" + aplngNewRecCnt + "'>" + apKigyoNm + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidKigyoNm" + aplngNewRecCnt + "' value='" + apKigyoNm + "'>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidKigyoCd" + aplngNewRecCnt + "' value='" + apKigyoCd + "'>";
	htmlstr = htmlstr + "</td>";

	htmlstr = htmlstr + "<td noWrap width='100px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntHacchu" + aplngNewRecCnt + "'>" + apHacchu + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidHacchu" + aplngNewRecCnt + "' value='" + apHacchu + "'></td>";	
	htmlstr = htmlstr + "<td noWrap width='100px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNouhin" + aplngNewRecCnt + "'>" + apNouhin + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNouhin" + aplngNewRecCnt + "' value='" + apNouhin + "'></td>";	
	htmlstr = htmlstr + "</tr>";
	htmlstr = htmlstr + "</TABLE>";
	
	agstrMkHtml[aglngCnt]=htmlstr;
	document.frmIchiran.hidRecCnt.value++;
	
    for (aplngIdx = 0; aplngIdx <= aglngCnt; aplngIdx++) {
        apstrTotalHtml = apstrTotalHtml + agstrMkHtml[aplngIdx];
    }

	parent.fraMeisai.divAddRows.innerHTML= apstrTotalHtml;
	
	//明細部の更新行数変更
	parent.fraMeisai.document.frmIchiran.hidUpdCnt.value++; 
    
	return true;
}

function afChange_AddMeisai(aplngShiiresakiCd,aplngEigyoCd,apstrEigyoNm,apHiduke,apKyujituKbn,apKigyoCd,apKigyoNm,apHacchu,apNouhin,apRecCnt,apUpdFlg)
{
	var htmlstr;
	var aplngCnt;
	var apBgColor;
	var apUpdPhase;
	var apKyujitu;
	
	//更新のとき
	if (apUpdFlg == 0) {
		apBgColor = "<%=MASTER_TABLE_FIELD %>";
		apUpdPhase = "1";
	}else{
		apBgColor = "Gray";
		apUpdPhase = "4";
	}	
	//休日か配送か
	if (apKyujituKbn == 0){
		apKyujitu = "休日";
	}else{
		apKyujitu = "配送";
	}	

	aplngCnt = document.frmIchiran.elements["hidAddRowNo" + apRecCnt].value;
	
	htmlstr = "<TABLE WIDTH='800px' height='26px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' ";
	htmlstr = htmlstr + " bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";

	htmlstr = htmlstr + "<tr bgcolor='" + apBgColor + "' id='trDataRow" + apRecCnt + "'>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidAddRowNo" + apRecCnt + "' value='" + aplngCnt + "'>";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + apRecCnt + "' value='" + apUpdPhase + "'>";	
	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidEigyoshoCd" + apRecCnt + "' value='" + aplngEigyoCd + "'>";
	htmlstr = htmlstr + "<td noWrap width='250px' ALIGN='left'>";
	htmlstr = htmlstr + "<font id='fntEigyoshoNm" + apRecCnt + "'>" + apstrEigyoNm + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidEigyoshoNm" + apRecCnt + "' value='" + apstrEigyoNm + "'></td>";
	htmlstr = htmlstr + "<td noWrap width='100px' ALIGN='center'>";
	htmlstr = htmlstr + "<A href='javascript:document.frmSyusei.hidPhase.value=1;";
	htmlstr = htmlstr + "document.frmSyusei.hidUpdPhase.value=frmIchiran.hidUpdPhase" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidShiiresakiCd.value=frmIchiran.hidShiiresakiCd.value;";
	htmlstr = htmlstr + "document.frmSyusei.hidEigyoshoCd.value=frmIchiran.hidEigyoshoCd" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidEigoshoNm.value=frmIchiran.hidEigyoshoNm" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidHiduke.value=frmIchiran.hidHiduke" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidKyujituKbn.value=frmIchiran.hidKyujituKbn" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidKigyoCd.value=frmIchiran.hidKigyoCd" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidKigyoNm.value=frmIchiran.hidKigyoNm" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidHacchu.value=frmIchiran.hidHacchu" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidNouhin.value=frmIchiran.hidNouhin" + apRecCnt + ".value;";
	htmlstr = htmlstr + "document.frmSyusei.hidIndex.value=" + apRecCnt + ";";
	htmlstr = htmlstr + "frmSyusei.submit();'>";
	
	htmlstr = htmlstr + "<font id='fntHiduke" + apRecCnt + "'>" + apHiduke + "</font></A>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidHiduke" + apRecCnt + "' value='" + apHiduke + "'></td>";	

	htmlstr = htmlstr + "<td noWrap width='70px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntKyujituKbnNm" + apRecCnt + "'>" + apKyujitu + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidKyujituKbn" + apRecCnt + "' value='" + apKyujituKbn + "'></td>";	

	htmlstr = htmlstr + "<td noWrap width='180px' ALIGN='Left'>";
	htmlstr = htmlstr + "<font id='fntKigyoNm" + apRecCnt + "'>" + apKigyoNm + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidKigyoNm" + apRecCnt + "' value='" + apKigyoNm + "'>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidKigyoCd" + apRecCnt + "' value='" + apKigyoCd + "'>";
	htmlstr = htmlstr + "</td>";

	htmlstr = htmlstr + "<td noWrap width='100px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntHacchu" + apRecCnt + "'>" + apHacchu + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidHacchu" + apRecCnt + "' value='" + apHacchu + "'></td>";	
	htmlstr = htmlstr + "<td noWrap width='100px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNouhin" + apRecCnt + "'>" + apNouhin + "</font>";
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNouhin" + apRecCnt + "' value='" + apNouhin + "'></td>";	
	htmlstr = htmlstr + "</tr>";
	htmlstr = htmlstr + "</TABLE>";
	
	agstrMkHtml[aplngCnt]=htmlstr;
    
	return true;
}


//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{

	var apIdx = 0;
	while (apIdx <= parent.fraMeisai.document.frmIchiran.hidRecCnt.value){
		//登録行か？
		var aphidUpdPhase = parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIdx].value;
		if(aphidUpdPhase != 0){
			if (confirm("編集されています、更新しますか？")==false){
				//入力部初期化
				parent.fraUpdate.document.frmNyuryoku.hidPhase.value=0;
				parent.fraUpdate.document.frmNyuryoku.hidPhase_Tuika.value=0;
				parent.fraUpdate.document.frmNyuryoku.submit();				

				frmIchiran.hidUpFlg.value=0;
				frmIchiran.submit();
				return true;
			}else{
				//入力部初期化
				parent.fraUpdate.document.frmNyuryoku.hidPhase.value=0;
				parent.fraUpdate.document.frmNyuryoku.hidPhase_Tuika.value=0;
				parent.fraUpdate.document.frmNyuryoku.submit();				

				frmIchiran.hidUpFlg.value=1;
				frmIchiran.submit();
				return true;
			}
		}
		apIdx++;
	}		
	//入力部初期化
	parent.fraUpdate.document.frmNyuryoku.hidPhase.value=0;
	parent.fraUpdate.document.frmNyuryoku.hidPhase_Tuika.value=0;
	parent.fraUpdate.document.frmNyuryoku.submit();
	
	frmIchiran.submit();		
	return true;
}

//更新ボタン押下時のメッセージ
function afUpdateMsg()
{
	if (confirm("更新しますか？")==false){
		return false;
	}

	frmIchiran.hidUpFlg.value=2;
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
	
	select case Request("hidUpFlg")
	'前／次ページボタン押下時（更新あり）	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call asMeisaiHTML

	'更新ボタン押下時
	case "2"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②更新終了のHTML表示
		call asUpOkHTML()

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
'************************************************************************
	
	dim apWhere	'Where条件

	'初期検索時Session変数をセット
	if Request("hidKensakuHoukou") = "" then
		'引継ﾕｰｻﾞID
		agstrUserId = Request("hidUserId")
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
		'引継仕入先コード
		aglngShiiresakiCd = Request("hidShiiresakiCd")			
	else
		'引継ﾕｰｻﾞID
		agstrUserId = Request("hidUserId")
		'明細部表示件数
		aglngHyoujikensu = Request("hidHyoujikensu")	
		'引継対象期間From
		aglngTaishoFrom = Request("hidTaishoFrom")	
		'引継対象期間To
		aglngTaishoTo = Request("hidTaishoTo")	
		'引継仕入先コード
		aglngShiiresakiCd = Request("hidShiiresakiCd")	
	end if

	'Where文作成
	apWhere = " WHERE (((仕入先CD)=" & aglngShiiresakiCd & ") AND "
	apWhere = apWhere & "((日付)>='" & aglngTaishoFrom & "' AND (日付)<='" & aglngTaishoTo & "'))"
			
	'SQL文作成
	xStr ="SELECT 営業所CD,営業所略称,日付,休日区分,企業CD,企業略称,発注日,納品日 "
	xStr = xStr & "FROM VM_仕入先ｶﾚﾝﾀﾞｰﾏｽﾀ抽出"
	xStr = xStr & apWhere
	xStr = xStr & " ORDER BY 営業所CD,日付"
	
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
'************************************************************************
	'HTML作成
	%>
	<body>
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
		<INPUT type="hidden" name="hidRecCnt" value="<%=ubound(agstrTblData,2)%>"> <%'表示行数%>
		<INPUT type="hidden" name="hidUpdCnt" value="0"> <%'更新行数%>
		<CENTER>
		<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=800>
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
						<TR>
						<TD>
							<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px" 
							onclick="afUpdateMsg();">
						</TD>
						</TR>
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
						<TR>
						<TD>
							<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px" 
							onclick="afUpdateMsg();">
						</TD>
						</TR>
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
						<TR>
						<TD>
							<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px"  
							onclick="afUpdateMsg();">
						</TD>
						</TR>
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
						<TR>
						<TD>
							<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px"  
							onclick="afUpdateMsg();">
						</TD>
						</TR>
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
	</form>
	
	<form action="nyuryoku.asp" method="post" name="frmSyusei" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidUpdPhase">
		<input type="hidden" name="hidShiiresakiCd">
		<input type="hidden" name="hidEigyoshoCd">
		<input type="hidden" name="hidEigoshoNm">
		<input type="hidden" name="hidHiduke">
		<input type="hidden" name="hidKyujituKbn">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="hidKigyoNm">
		<input type="hidden" name="hidHacchu">
		<input type="hidden" name="hidNouhin">
		<input type="hidden" name="hidIndex">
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
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim apstrEigyoshoNm		'営業所名
	Dim apstrKigyoNm		'企業名	
%>
	<table WIDTH="800px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td noWrap width="250px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">営業所名</font></td>
			<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">日付</font></td>
			<td noWrap width="70px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">休日区分</font></td>
			<td noWrap width="180px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">企業名</font></td>
			<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">発注日</font></td>
			<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">納品日</font></td>
		</tr>
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
			<tr id="trDataRow<%=aplngIdx %>">
				<INPUT type="hidden" name="hidUpdPhase<%=aplngIdx %>" value='0'> <%'更新フェイズ%>
				<INPUT type="hidden" name="hidEigyoshoCd<%=aplngIdx %>" value='<%= cfSetSpace(agstrTblData(0,aplngIdx))%>' >	<%'営業所コード%>
				<% if cint(cfSetSpace(agstrTblData(0,aplngIdx))) = 0 then  
					  apstrEigyoshoNm = "全営業所"
				   else
					  apstrEigyoshoNm = cfSetSpace(agstrTblData(1,aplngIdx))
				   end if %>
				<td noWrap width="250px" ALIGN="left">
					<font id="fntEigyoshoNm<%=aplngIdx %>"><% = apstrEigyoshoNm %></font>
					<INPUT type="hidden" name="hidEigyoshoNm<%=aplngIdx %>" value="<%= apstrEigyoshoNm %>">
				</td>
				<td noWrap width="100px" ALIGN="center">
					<A href="javascript:document.frmSyusei.hidPhase.value=1;
					 document.frmSyusei.hidUpdPhase.value=frmIchiran.hidUpdPhase<%=aplngIdx%>.value;
					 document.frmSyusei.hidShiiresakiCd.value=frmIchiran.hidShiiresakiCd.value;
					 document.frmSyusei.hidEigyoshoCd.value=frmIchiran.hidEigyoshoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidEigoshoNm.value=frmIchiran.hidEigyoshoNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidHiduke.value=frmIchiran.hidHiduke<%=aplngIdx%>.value;
					 document.frmSyusei.hidKyujituKbn.value=frmIchiran.hidKyujituKbn<%=aplngIdx%>.value;
					 document.frmSyusei.hidKigyoCd.value=frmIchiran.hidKigyoCd<%=aplngIdx%>.value;
					 document.frmSyusei.hidKigyoNm.value=frmIchiran.hidKigyoNm<%=aplngIdx%>.value;
					 document.frmSyusei.hidHacchu.value=frmIchiran.hidHacchu<%=aplngIdx%>.value;
					 document.frmSyusei.hidNouhin.value=frmIchiran.hidNouhin<%=aplngIdx%>.value;
					 document.frmSyusei.hidIndex.value=<%=aplngIdx%>;
					 frmSyusei.submit();">
					<font id="fntHiduke<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(2,aplngIdx)) %></font>
					</A>				
					<INPUT type="hidden" name="hidHiduke<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(2,aplngIdx))%>">
				</td>
				<td noWrap width="70px" ALIGN="center">
<%					if cint(agstrTblData(3,aplngIdx)) = 0 then%>				
						<font id="fntKyujituKbnNm<%=aplngIdx %>">休日</font>
<%					else%>
						<font id="fntKyujituKbnNm<%=aplngIdx %>">配送</font>
<%					end if%>
					<INPUT type="hidden" name="hidKyujituKbn<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(3,aplngIdx))%>">
				</td>
				
				<td noWrap width="180px" ALIGN="Left">
<%				    if cfSetSpace(agstrTblData(4,aplngIdx)) = "0" and cint(agstrTblData(3,aplngIdx)) = 1 then  
						apstrKigyoNm = "全企業"
				    else
						apstrKigyoNm = cfSetSpace(agstrTblData(5,aplngIdx))
					end if%>
					<font id="fntKigyoNm<%=aplngIdx %>"><%=apstrKigyoNm%></font>
					<INPUT type="hidden" name="hidKigyoNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(5,aplngIdx))%>">
					<INPUT type="hidden" name="hidKigyoCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(4,aplngIdx))%>">
				</td>

				<td noWrap width="100px" ALIGN="center">
					<font id="fntHacchu<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(6,aplngIdx)) %></font>
					<INPUT type="hidden" name="hidHacchu<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(6,aplngIdx))%>">
				</td>
				<td noWrap width="100px" ALIGN="center">
					<font id="fntNouhin<%=aplngIdx %>"><%= cfSetSpace(agstrTblData(7,aplngIdx)) %></font>
					<INPUT type="hidden" name="hidNouhin<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(7,aplngIdx))%>">
				</td>
			</tr>
<%		next%>
	</table>
	<div id="divAddRows"></div>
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
		<td NOWRAP align="center"><font color="red"><strong>データベースエラー(管理者に問い合わせてください)<strong></font>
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
'************************************************************************
	'HTML作成
'	<body onload="afGetMeisaiCnt();">
%>
	<body>
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
		<INPUT type="hidden" name="hidRecCnt" value="-1"> <%'表示行数%>
		<INPUT type="hidden" name="hidUpdCnt" value="0"> <%'更新行数%>
		<CENTER>
		<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=800>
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
						<TR>
						<TD>
							<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px" width=75 
							onclick="afUpdateMsg();">
						</TD>
						</TR>
					</TABLE>
				</TD>
			</TR>
		</TABLE>
		<table WIDTH="800px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td noWrap width="250px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">営業所名</font></td>
				<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">日付</font></td>
				<td noWrap width="70px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">休日区分</font></td>
				<td noWrap width="180px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">企業名</font></td>
				<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">発注日</font></td>
				<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">納品日</font></td>
			</tr>
		</TABLE>
		<div id="divAddRows"></div>
		<input type="hidden" name="hidKensakuHoukou" >
		<input type="hidden" name="hidRcdNumber">
		<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
		<input type="hidden" name="hidHyoujikensu" value="<% = aglngHyoujikensu %>">
		<input type="hidden" name="hidTaishoFrom" value="<% = aglngTaishoFrom %>">
		<input type="hidden" name="hidTaishoTo" value="<% = aglngTaishoTo %>">
		<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">
		<INPUT type="hidden" name="hidUpFlg" value="0">
	</form>

	<form action="nyuryoku.asp" method="post" name="frmSyusei" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidUpdPhase">
		<input type="hidden" name="hidShiiresakiCd">
		<input type="hidden" name="hidEigyoshoCd">
		<input type="hidden" name="hidEigoshoNm">
		<input type="hidden" name="hidHiduke">
		<input type="hidden" name="hidHacchu">
		<input type="hidden" name="hidKyujituKbn">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="hidKigyoNm">
		<input type="hidden" name="hidNouhin">
		<input type="hidden" name="hidIndex">
	</form>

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
'************************************************************************

Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintSentaku		'選択区分
Dim apintMainichi		'毎日区分
Dim apintMeisaiCnt		'明細件数
Dim apstrMeisaiData		'更新内容
Dim apUpdCnt			'更新行数
Dim apstrSysDate		'システム日付

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	'明細件数セット
	apintMeisaiCnt = Request("hidRecCnt")
	
	apUpdCnt = -1
	for apintIndex = 0 to apintMeisaiCnt
		'未更新行は対象としない
		if Request("hidUpdPhase" & apintIndex) <> 0 then
			'明細データセット（更新フェイズ・営業所CD・日付・休日区分・企業CD・発注日・納品日） 48×25件分
			apstrMeisaiData = apstrMeisaiData & Request("hidUpdPhase" & apintIndex) & right("00000000" & Request("hidEigyoshoCd" & apintIndex),8) & Request("hidHiduke" & apintIndex) & Request("hidKyujituKbn" & apintIndex) & right("00000000" & Request("hidKigyoCd" & apintIndex),8) & Request("hidHacchu" & apintIndex) & Request("hidNouhin" & apintIndex)
			apUpdCnt = apUpdCnt + 1
		end if	
	next
	
	'更新日付セット
	apstrSysDate = cfSetDatetime()
	
	if apUpdCnt < 0 then 
		afUpdate = true
		exit function
	end if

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
		.CommandText = "PM_仕入先ｶﾚﾝﾀﾞ更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)										'結果戻り値
		.Parameters.Append .CreateParameter("ShiiresakiCd",3,1,,Request("hidShiiresakiCd"))			'仕入先CD
		.Parameters.Append .CreateParameter("MeisaiData",200,1,1200,apstrMeisaiData)				'明細データ
		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,apUpdCnt+1)							'明細カウント
		.Parameters.Append .CreateParameter("UserID",200,1,8,Request("hidUserId"))					'ﾕｰｻﾞｰID
		.Parameters.Append .CreateParameter("UpdDate",200,1,19,apstrSysDate)						'更新日付
		
		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
		objConn.BeginTrans			
		'実行
		.Execute
		If .Parameters("Return_Value").Value = 0 Then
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
Sub asUpOkHTML()
'************************************************************************
'*  関数名　　: Sub asUpOkHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
%>
	<BODY onload="afRedraw_fraUpdate();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red"><strong>更新が終了しました	</strong></font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
End Sub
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

	select case Request("errorCd")
	case 10
	'M_仕入先ｶﾚﾝﾀﾞ追加失敗
		apstrErrorMsg = "データの追加に失敗しました"
	case 20
	'M_仕入先ｶﾚﾝﾀﾞ更新失敗
		apstrErrorMsg = "データの更新に失敗しました"
	case 30
	'M_仕入先ｶﾚﾝﾀﾞ削除失敗
		apstrErrorMsg = "データの削除に失敗しました"
	case "100"
	'仕入先マスタにデータナシ
		apstrErrorMsg = "仕入先マスタに必要なデータが存在しませんでした"
	case "200"
	'営業所マスタにデータなし
		apstrErrorMsg = "営業所マスタに必要なデータが存在しませんでした"
	case "300"
	'更新データが未存在
		apstrErrorMsg = "他ユーザーにより仕入先カレンダマスタのデータが削除されています"
	case "400"
	'登録データが既に存在
		apstrErrorMsg = "他ユーザーにより仕入先カレンダマスタに既にデータが登録されています"
	case "500"
	'企業選択マスタにデータなし
		apstrErrorMsg = "企業選択マスタに必要なデータが存在しませんでした"
	case else
	'データベースエラー
		apstrErrorMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

	'HTML作成
	%>
	<BODY onload="afRedraw_fraUpdate();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red"><strong><%=apstrErrorMsg%></strong></font>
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
