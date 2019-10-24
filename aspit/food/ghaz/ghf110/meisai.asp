<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="common/vbscript_meisai.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai.asp
'*  機能概要	: 明細画面を表示
'*  備考		:
'*  更新履歴	: 2002/09/18 Ver 001 版数を001とする  by 山村
'*				: 2004/02/13 Ver 002 操作監視履歴作成処理追加  by toho大森
'*				: 2005/07/12 Ver 003 科目・配送部門・配送パターン対応  by toho大森
'*				: 2007/08/06 Rev 7.8.6   発注済検索ボタン機能変更対応 by 飯塚
'*				: 2007/11/12 Rev 7.11.12 発注入力日から日付またぎした場合の不具合に対応 by 安倍
'*				: 2008/04/25 Rev 8.4.25  [食材名]での絞込機能追加対応　by 大庭 
'*				: 2009/01/18 Rev 9.2.18  イートアンド対応　by M.Iiduka
'*				: 2011/01/28 Rev 11.1.28 バグ修正 ①発注想定日と納品日が8日以上離れている場合に締時間を過ぎたかどうかの判断が効かない
'*				:                                 ②科目指定無しで数量入力後に科目指定して数量入力すると指定無しのデータが0でクリアされる by 鈴木
'*				: 2011/03/31 Rev 11.3.31 iPhone/iPad対応 by 鈴木
'*				: Rev 12.2.14 操作ログ出力対応
'*				:             haisocommon→haisocommon2に変更 kensakuと合わせる為で内容の変更は無い by 田坂
'*				: Rev 14.9.22 発注量制限対応 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<%
	Dim agResWKTime
	Dim agFlgDispStatus
	
	agFlgDispStatus = False
	
	'DB接続
	If Not(cfConnectDatabase) Then
		'ｴﾗｰﾛｸﾞ出力
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","ghf110")
		Call asDisplayMsg(99)
		Response.End
	End If
	
	'ﾒｲﾝ処理
	Call asMain
	
	Call cfSrchWriteEndLog(false,agResWKTime)
	
	'DB接続解除
	Call cfCloseDatabase
%>

<%
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	Server.ScriptTimeout=600
	
	'引継値取得
	Call asGetPostValues()
	
	'M_店舗から地区CDを抽出
	If Not afGetChikuCode() Then
		Call asDisplayMsg(agintError)
		Exit Sub
	End If
	
	' 発注入力日が過去になっていないかチェック
	If Not afChkHacchuDay() Then
		Call asDisplayMsg(agintError)
		Exit Sub
	End If
	
	If agintWkFlg = "1" Then
		'ワーク未作成の場合
		
        '操作ログ出力(検索開始時)
        Call asPutUserActionLog_Search_Start(Request.Form("hidZumi"),Request.Form("selKensu"),Request.Form("hidPhase"),Request.Form("selHBunrui"),Request.Form("selShiiresaki"),Request.Form("selDaibunrui"),Request.Form("txtSyokuzai"),Request.Form("hidBaseDay"))

		'操作監視履歴作成処理－検索実行時にログ作成
		agResWKTime = Format(Now, "yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
		Call cfSrchWriteLog(False, agResWKTime)

		'☆☆☆　Satus表示
		apcntStatus=20
		Call csSetPGSTATUS_H()
		agFlgDispStatus = True
		
		'WK作成
		If Not afCreateWK() Then
			Call asDisplayMsg(agintError)
			Exit Sub
		End If
		
		'☆☆☆　Satus表示
		Call csSetPGSTATUS_Bar(1)
		
	Else
		'ワークが既に作成されている場合
		Select Case agintPhase
			Case 1,0
				'☆☆☆　Satus表示
				Call csSetPGSTATUS_Dummy
				agFlgDispStatus = True
				
				'WKの更新
				If Not afUpdateWK() Then
					Call asDisplayMsg(agintError)
					Exit Sub
				End If
			Case 3
				'☆☆☆　Satus表示
				apcntStatus=20
				Call csSetPGSTATUS_H()
				agFlgDispStatus = True
				
				'WKの更新
				If Not afUpdateWK() Then
					Call asDisplayMsg(agintError)
					Exit Sub
				End If
				
				'WK→H_発注予定F
				If Not afUpdateYoteiF() Then
					Call asDisplayMsg(agintError)
					Exit Sub
				End If
				
				'メッセージ表示
				Call asDisplayMsg(1)
				
				Exit Sub
		End Select
	End If	

	'WKﾃﾞｰﾀ取得
	If Not afGetWK() Then
	    If (agintWkFlg = "1") And (agintError = SQL_DATA_NONE) Then
            '操作ログ出力(検索終了時)
            Call asPutUserActionLog_Search_End(aglngRecCnt)
	    End If

		Call asDisplayMsg(agintError)
		Exit Sub
	End If
	
	'☆☆☆　Satus表示
	If agintWkFlg = "1" Then
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
	End If

	'HTML作成
	Call asMakeHTML
	
	If agintWkFlg = "1" Then
        '操作ログ出力(検索終了時)
        Call asPutUserActionLog_Search_End(aglngRecCnt)
	End If

End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/12 Ver 002 科目対応  by toho大森
'*            : 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'*            : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*            : Rev 12.2.27 金額入力チェック変更(10桁→8桁)by 田坂
'************************************************************************
	Dim xCol
	Dim xLoopCnt
	Dim xType(6,2)		'予約数量表示用
	Dim xWeekDay		'発注曜日
	Dim xColor			'ｶﾗｰ
	Dim xTekiyoDisp		'摘要有無表示
	Dim xTekiyoInputKbn	'摘要入力用引数
	
	xWeekDay = WeekDay(agstrHattyuDay)
	
%>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.document.frmKensaku.hidWkTime.value = "<%=agstrWkTime%>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraTitle.varPhase = "<%=agintPhase%>";
	parent.fraTitle.varBaseDay = "<%=agstrBaseDay%>";
	parent.fraTitle.varGamenFlg=true;
}

//更新前チェック
function ChkKoushin()
{	
	var xRow;
	var xCol;
	var xSeigen;
	var xSeigenWeek;
	var xSuSummary;
	var xFocusCol;
	<%If ubound(agstrWkData,2) > 0 Then%>
	for (xRow=0; xRow <= <% = ubound(agstrWkData,2) %>; xRow++){
		
		// 制限設定の有無を確認
		xSeigen     = parseFloat(frmKoushin.elements['hidSeigenCalc_Seigen'][xRow].value);
		xSeigenWeek = parseFloat(frmKoushin.elements['hidSeigenCalc_SeigenWeek'][xRow].value);
		xSuSummary  = 0;
		xFocusCol   = 0;
		for (xCol=0;xCol<7;xCol++){
			if (frmKoushin.elements['txtSu'+xCol][xRow].type=='text'){
		<% csIsNumeric2 "frmKoushin.elements['txtSu'+xCol][xRow]","7","1" %>
				if (frmKoushin.elements['txtSu'+xCol][xRow].value>9999999.9){
					alert("入力桁数の制限を超えています");
					frmKoushin.elements['txtSu'+xCol][xRow].focus();
					return false;
				}
				if (frmKoushin.elements['txtSu'+xCol][xRow].value<0){
					alert("発注量はマイナス入力できません");
					frmKoushin.elements['txtSu'+xCol][xRow].focus();
					return false;
				}
				if (frmKoushin.elements['txtSu'+xCol][xRow].value*frmKoushin.hidIrisu[xRow].value*frmKoushin.hidTanka[xRow].value>99999999){
					alert("金額の入力桁数が制限を超えています");
					frmKoushin.elements['txtSu'+xCol][xRow].focus();
					return false;
				}
				
				// 発注量制限（単日） ※制限設定ありかつ入力有りの場合のみ
				//if ((xSeigen > 0) && (frmKoushin.elements['txtSu'+xCol][xRow].value != '')) {
				//	if (parseFloat(frmKoushin.elements['txtSu'+xCol][xRow].value) > xSeigen) {
				//		alert("発注量制限数を超えています");
				//		frmKoushin.elements['txtSu'+xCol][xRow].focus();
				//		return false;
				//	}
				//}
				if ((xFocusCol == 0) && (frmKoushin.elements['txtSu'+xCol][xRow].value != '')) {
					xFocusCol = xCol;
				}
			}
			if ((xSeigenWeek > 0) && (frmKoushin.elements['txtSu'+xCol][xRow].value != '')) {
				xSuSummary += parseFloat(frmKoushin.elements['txtSu'+xCol][xRow].value);
			}
		}
		
		// 発注量制限（週間） ※制限設定ありの場合のみ
		if ((xSeigenWeek > 0) && (xSuSummary > xSeigenWeek)) {
			alert("週間合計の発注量制限数を超えています");
			frmKoushin.elements['txtSu'+xFocusCol][xRow].focus();
			return false;
		}
	}
	<%Else%>
	
	// 制限設定の有無を確認
	xSeigen     = parseFloat(frmKoushin.elements['hidSeigenCalc_Seigen'].value);
	xSeigenWeek = parseFloat(frmKoushin.elements['hidSeigenCalc_SeigenWeek'].value);
	xSuSummary  = 0;
	xFocusCol   = 0;
	for (xCol=0;xCol<7;xCol++){
		if (frmKoushin.elements['txtSu'+xCol].type=='text'){
		<% csIsNumeric2 "frmKoushin.elements['txtSu'+xCol]","7","1" %>
			if (frmKoushin.elements['txtSu'+xCol].value>9999999.9){
				alert("入力桁数の制限を超えています");
				frmKoushin.elements['txtSu'+xCol].focus();
				return false;
			}
			if (frmKoushin.elements['txtSu'+xCol].value<0){
				alert("発注量はマイナス入力できません");
				frmKoushin.elements['txtSu'+xCol].focus();
				return false;
			}
			if (frmKoushin.elements['txtSu'+xCol].value*frmKoushin.hidIrisu.value*frmKoushin.hidTanka.value>99999999){
				alert("金額の入力桁数が制限を超えています");
				frmKoushin.elements['txtSu'+xCol].focus();
				return false;
			}
			// 発注量制限
			if ((xSeigen > 0) && (frmKoushin.elements['txtSu'+xCol].value != '')) {
				if (parseFloat(frmKoushin.elements['txtSu'+xCol].value) > xSeigen) {
					alert("発注量制限数を超えています");
					frmKoushin.elements['txtSu'+xCol].focus();
					return false;
				}
			}
			if ((xFocusCol == 0) && (frmKoushin.elements['txtSu'+xCol].value != '')) {
				xFocusCol = xCol;
			}
		}
		
		if ((xSeigenWeek > 0) && (frmKoushin.elements['txtSu'+xCol].value != '')) {
			xSuSummary += parseFloat(frmKoushin.elements['txtSu'+xCol].value);
		}
	}
	
	// 発注量制限（週間） ※制限設定ありの場合のみ
	if ((xSeigenWeek > 0) && (xSuSummary > xSeigenWeek)) {
		alert("週間合計の発注量制限数を超えています");
		frmKoushin.elements['txtSu'+xFocusCol].focus();
		return false;
	}
	
	<%End If%>	
	return true;
}

//指定ページへ移動
function MovePage(xNum)
{
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidRecNum.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmKoushin.submit();
}

//enter時、タブ移動処理
function afChgTab(xColumnNo,xIdx)
{
	var xExitFlg;
	var xColumnNm;
	var xCount;
	var xMaxCount;
	var xRow

	//まずは明細フレームにフォーカス
	top.fraMeisai.focus();

	xRow = frmKoushin.hidRowCount.value;//行数
	xMaxCount = (xRow+1) * 7;//最大でも（行数*7週）
	xCount = 0;
	xExitFlg = 0;
	do{
		if(xIdx==xRow){//最終行の場合、次列先頭へ
			if(xColumnNo==6){//次列がなければ先頭列へ
				xColumnNm = 'txtSu0';
				xColumnNo = 0;
			}else{
				xColumnNm = 'txtSu' + (xColumnNo + 1);
				xColumnNo = xColumnNo + 1;
			}
			xIdx = -1;
		}else{
			xColumnNm = 'txtSu' + xColumnNo;
		}
		
		if(xRow==0){
			if(frmKoushin.elements[xColumnNm].type=='text'){
				frmKoushin.elements[xColumnNm].focus();
				xExitFlg = 1;
			}
		}else{		
			if(frmKoushin.elements[xColumnNm][xIdx + 1].type=='text'){
				frmKoushin.elements[xColumnNm][xIdx + 1].focus();
				xExitFlg = 1;
			}
		}
		
		xIdx = xIdx + 1;
		
		//70周したらセットフォーカスする箇所なし
		xCount = xCount + 1;
		if(xCount==xMaxCount){
			xExitFlg = 1;
		}
		
	}while(xExitFlg==0)
	
}

<%
Call csFuncIsNumeric
%>
//-->
</script>
</head>
<body onload="frmChangePage.submit();CommandRedrawKoushinOK();afChgTab(0,-1);">
<table  BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP align="center" valign="top">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
			<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<%For xLoopCnt = 0 To UBound(agstrWkData,2)%>
			<%
			xTekiyoInputKbn=""
			for xCol=0 to 6
				select case agstrWkData(xCol+G_CON_WKCOL_NOUHIN0,xLoopCnt)
				case "-1"	'範囲外
					xType(xCol,0)="hidden"
					xType(xCol,1)="&nbsp;"
					xType(xCol,2)="DarkGray"
					xTekiyoInputKbn=xTekiyoInputKbn & "0"
				case "0"	'入力不可
					xType(xCol,0)="hidden"
					if agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt) = "0" then
						xType(xCol,1)="&nbsp;"
					else
						xType(xCol,1)=agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)
					end if
					xType(xCol,2)="LightSteelBlue"
					xTekiyoInputKbn=xTekiyoInputKbn & "0"
				case else	'入力可
					if agintPhase = "0" then	
					'週間入力
						xType(xCol,0)="text"
						xType(xCol,1)=""
						agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)=afNull(agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt))
						if cstr(agstrWkData(xCol+G_CON_WKCOL_NOUHIN0,xLoopCnt)) = cstr(xWeekDay) then
							xType(xCol,2)=ORDER_TABLE_FIELD
						else
							xType(xCol,2)=ORDER_TABLE_FIELD
						end if
						xTekiyoInputKbn=xTekiyoInputKbn & "1"
					else
						if cstr(agstrWkData(xCol+G_CON_WKCOL_NOUHIN0,xLoopCnt)) = cstr(xWeekDay) then
							xType(xCol,0)="text"
							xType(xCol,1)=""
							agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)=afNull(agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt))
							xType(xCol,2)=ORDER_TABLE_FIELD
							xTekiyoInputKbn=xTekiyoInputKbn & "1"
						else
							xType(xCol,0)="hidden"
							if agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt) = "0" then
								xType(xCol,1)="&nbsp;"
							else
								xType(xCol,1)=agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)
							end if
							xType(xCol,2)=ORDER_TABLE_FIELD
							xTekiyoInputKbn=xTekiyoInputKbn & "0"
						end if
					end if					
				end select
			next
			if agstrWkData(G_CON_WKCOL_NOUHIN0,xLoopCnt) = "-1" then
				agstrWkData(G_CON_WKCOL_ZENSU,xLoopCnt) = 0
			end if
			if agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt) <> "" then
				agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt) = "&nbsp;【" & agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt) & "】"
			end if
			if xLoopCnt mod 2 = 0 then
				xColor = ORDER_TABLE_FIELD		'偶数行
			else
				xColor = PURCHASE_TABLE_SYUKKA	'奇数行
			end if
			if Request("hidTekiyoDispKbn")="1" then
				if agstrWkData(G_CON_WKCOL_TEKIYOCD0,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD1,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD2,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD3,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD4,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD5,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD6,xLoopCnt)<>"0" _
				  or agstrWkData(G_CON_WKCOL_TEKIYO0,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO1,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO2,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO3,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO4,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO5,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO6,xLoopCnt)<>"" then
					xTekiyoDisp = "有"
				else
					xTekiyoDisp ="&nbsp;"
				end if
			end if
			%>
			<tr height="24px" bgcolor="<%=xColor%>" onclick="window.status=hidStatus<%=xLoopCnt%>.value;">
				<%If Request("hidTekiyoDispKbn") = "1" Then%>
				<td width="2%" align="center" ><%=xTekiyoDisp%></td>
				<td width="23%" align="left" >
				<%Else%>
				<td width="25%" align="left" >
				<%End If%>
					<%If agstrWkData(G_CON_WKCOL_TEKIYO,xLoopCnt)<>"0" And xTekiyoInputKbn<>"0000000" Then%>
					<a href="javascript:parent.fraTitle.asOpenWin('<%=agstrWkTime%>','<%=agstrWkData(G_CON_WKCOL_SYOKUCD,xLoopCnt)%>','<%=agstrBaseDay%>','<%=xTekiyoInputKbn%>');">
						<%=agstrWkData(G_CON_WKCOL_SYOKUNM,xLoopCnt) & agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt)%>
					</a>
					<%Else%>
					<%=agstrWkData(G_CON_WKCOL_SYOKUNM,xLoopCnt) & agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt)%>
					<%End If%>
				</td>	
				<td nowrap width="5%" align="right"                           > <%= agstrWkData(G_CON_WKCOL_IRISU,xLoopCnt)%><input type="hidden" name="hidIrisu" value="<%=agstrWkData(G_CON_WKCOL_IRISU,xLoopCnt)%>"></td>
				<td nowrap width="5%" align="center"                          > <%= agstrWkData(G_CON_WKCOL_TANI,xLoopCnt)%></td>
				<td nowrap width="5%" align="right" bgcolor="#B2FFBF"         > <%If agstrWkData(G_CON_WKCOL_SU,xLoopCnt)="0" Then%>&nbsp;<%Else%><%=agstrWkData(G_CON_WKCOL_SU,xLoopCnt)%><%End If%></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(0,2)%>"> <%= xType(0,1)%><input type="<%= xType(0,0)%>" style="width:100%" name="txtSu0" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU0,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(0,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(1,2)%>"> <%= xType(1,1)%><input type="<%= xType(1,0)%>" style="width:100%" name="txtSu1" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU1,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(1,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(2,2)%>"> <%= xType(2,1)%><input type="<%= xType(2,0)%>" style="width:100%" name="txtSu2" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU2,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(2,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(3,2)%>"> <%= xType(3,1)%><input type="<%= xType(3,0)%>" style="width:100%" name="txtSu3" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU3,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(3,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(4,2)%>"> <%= xType(4,1)%><input type="<%= xType(4,0)%>" style="width:100%" name="txtSu4" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU4,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(4,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(5,2)%>"> <%= xType(5,1)%><input type="<%= xType(5,0)%>" style="width:100%" name="txtSu5" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU5,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(5,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right" bgcolor="<%= xType(6,2)%>"> <%= xType(6,1)%><input type="<%= xType(6,0)%>" style="width:100%" name="txtSu6" maxlength="9" style="text-align:right" value="<%=agstrWkData(G_CON_WKCOL_SU6,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.select();window.status=hidStatus<%=xLoopCnt%>.value;" onkeyup="if(window.event.keyCode==13){afChgTab(6,<%= xLoopCnt%>);}"></td>
				<td nowrap width="5%" align="right"                           > <%= agstrWkData(G_CON_WKCOL_RUIKEI,xLoopCnt)%></td>
				<td nowrap width="5%" align="right" bgcolor="#B2FFBF"         > <%= agstrWkData(G_CON_WKCOL_ZENSU,xLoopCnt)%></td>
				<td nowrap width="6%" align="right"                           > <%= FormatNumber(agstrWkData(G_CON_WKCOL_TANKA,xLoopCnt),2,,,-1)%> <input type="hidden" name="hidTanka" value="<%=agstrWkData(G_CON_WKCOL_TANKA,xLoopCnt)%>"></td>
				<td nowrap width="9%" align="right"                           > <%= FormatNumber(agstrWkData(G_CON_WKCOL_KINGAKU,xLoopCnt),0,,,-1)%>
					<input type="hidden" name="hidShiireCd"            value="<%=agstrWkData(G_CON_WKCOL_GYOSYACD,xLoopCnt)%>">
					<input type="hidden" name="hidSyokuzaiCd"          value="<%=agstrWkData(G_CON_WKCOL_SYOKUCD,xLoopCnt)%>">
					<input type="hidden" name="hidGSyokuzaiCd"         value="<%=agstrWkData(G_CON_WKCOL_GYOSYOKUCD,xLoopCnt)%>">
					<input type="hidden" name="hidStatus<%=xLoopCnt%>" value="ｺｰﾄﾞ：<%=agstrWkData(G_CON_WKCOL_SYOKUCD,xLoopCnt)%>, 分類名：<%=agstrWkData(G_CON_WKCOL_BUNRUINM,xLoopCnt)%>, 仕入先名：<%=agstrWkData(G_CON_WKCOL_GYOSYANM,xLoopCnt)%>">
				</td>
			</tr>
			
			<%'発注量制限計算用%>
			<input type="hidden" name="hidSeigenCalc_Seigen"     value="<%=agstrWkData(G_CON_WKCOL_SEIGEN, xLoopCnt)%>">
			<input type="hidden" name="hidSeigenCalc_SeigenWeek" value="<%=agstrWkData(G_CON_WKCOL_SEIGENWEEK, xLoopCnt)%>">
			
			<%Next%>
			</table>
			<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
			<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd %>">
			<input type="hidden" name="hidKamokuCd"      value="<%= aglngKamokuCd %>">
			<input type="hidden" name="selShiiresaki"    value="<%= Request("selShiiresaki") %>">
			<input type="hidden" name="selDaibunrui"     value="<%= aglngBunruiCd %>">
			<input type="hidden" name="selHBunrui"       value="<%= aglngHBunruiCd %>">
			<input type="hidden" name="hidPhase"         value="<%= agintPhase %>">
			<input type="hidden" name="hidBaseDay"       value="<%= agstrBaseDay %>">
			<input type="hidden" name="hidHattyuDay"     value="<%= agstrHattyuDay %>">
			<input type="hidden" name="hidWkTime"        value="<%= agstrWkTime %>">
			<input type="hidden" name="hidPageHoukou"    value="0">
			<input type="hidden" name="selKensu"         value="<%= agintHyojiKensu%>">
			<input type="hidden" name="hidRecNum"        value="<%= aglngRecNum %>">
			<input type="hidden" name="hidRecCnt"        value="<%= aglngRecCnt %>">
			<input type="hidden" name="hidResult"        value="<%= agstrHyojiResult %>">
			<input type="hidden" name="hidZumi"          value="<%= Request("hidZumi") %>">
			<input type="hidden" name="hidTekiyoDispKbn" value="<%= Request("hidTekiyoDispKbn") %>">
			<input type="hidden" name="txtSyokuzai"      value="<%= Request("txtSyokuzai") %>">
			<input type="hidden" name="hidRowCount"      value="<%= UBound(agstrWkData,2)%>">
		</form>
	</td>
</tr>
</table>
<form action="change.asp" method="post" name="frmChangePage" target="fraChangePage">
	<input type="hidden" name="hidRecNum"        value="<%= aglngRecNum %>">
	<input type="hidden" name="hidRecCnt"        value="<%= aglngRecCnt %>">
	<input type="hidden" name="hidResult"        value="<%= agstrHyojiResult %>">
	<input type="hidden" name="selKensu"         value="<%= agintHyojiKensu%>">
	<input type="hidden" name="hidBaseDay"       value="<%= agstrBaseDay %>">
	<input type="hidden" name="hidTekiyoDispKbn" value="<%= Request("hidTekiyoDispKbn") %>">
	<input type="hidden" name="hidTotalKingaku"  value="<%= agstrWkData(G_CON_WKCOL_RUIKEIKIN,0) %>">
</form>
</body>

<%
End Sub
%>


<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: pMsgCd:ﾒｯｾ-ｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/20 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim apstrMsg	'ｴﾗｰﾒｯｾｰｼﾞ
	Dim apstrJava	'Java
	Dim xIdx		'ｶｳﾝﾀ
	Dim xShiiresaki '仕入先CD
	
	If agFlgDispStatus = True Then
		'☆☆☆　Satus表示
		Call csSetPGSTATUS_F
	End If
	
	select case pMsgCd
		case 1
			apstrMsg = "発注データを確かに更新しました"
			apstrJava = "afOnloadDefault();alert('更新されました')"
		case 3
			apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
		case 5
			apstrMsg = "更新するデータがありませんでした"
		case 10
			apstrMsg = "他ユーザからの更新がありました<br>	検索からやり直してください"
			apstrJava = "afOnloadDefault();"
		case 11
			apstrMsg = "下記の仕入先が締時間を過ぎました<br>検索からやり直してください"
			apstrJava = "afOnloadDefault();"
		case 12
			apstrMsg = "日付をまたいでの入力はできません<br>検索からやり直してください"
			apstrJava = "afOnloadDefault();"
		case 20
			apstrMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
		case 21
			apstrMsg = "仕入先関連マスタが変更されています<br>	検索からやり直してください"
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case else
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<script Language="JavaScript">
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
	parent.fraTitle.varGamenFlg=false;
}	

function afOnloadDefault()
{
	parent.fraKensaku.document.frmKensaku.hidWkTime.value = '';
	parent.fraTitle.varUpdFlg=false;
}

function ChkKoushin()
{
	return true;	
}

history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%If agFlgDispStatus = True Then%>
<body onload="CommandRedrawNone();frmNull.submit();idStatus.innerText='';<%=apstrJava%>">
<%Else%>
<body onload="CommandRedrawNone();frmNull.submit();">
<%End If%>
<table width="100%" height="100%">
<tr>
	<td valign="center">
		<table width="100%">
		<tr>
			<td align="center">
				<form action="../null.asp" method="post" name="frmNull" target="fraChangePage">
				</form>
				<strong><font color="red"><%=apstrMsg%></font></strong>
			</td>
		</tr>
		<%If pMsgCd = 11 Then%>
		<tr>
			<td align="center">
				<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=ORDER_TABLE_BORDERCOLOR%>" bordercolordark="<%=ORDER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ORDER_TABLE_BORDERCOLORLIGHT%>">
				<tr Height="23px">
					<td width="70px" bgcolor="<%=ORDER_TABLE_TITLE%>">
						<font color="white">仕入先ｺｰﾄﾞ</font>
					</td>
					<td width="230px" bgcolor="<%=ORDER_TABLE_TITLE%>">
						<font color="white">仕入先名称</font>
					</td>
				</tr>
				<%
				xShiiresaki = ""
				for xIdx = 0 to Ubound(agstrShimeOut,2)
					if CStr(xShiiresaki) <> CStr(agstrShimeOut(0,xIdx)) then
				%>
				<tr Height="23px">
					<td align="right" bgcolor="<%=ORDER_TABLE_FIELD%>"><%=agstrShimeOut(0,xIdx)%></td>
					<td align="left" bgcolor="<%=ORDER_TABLE_FIELD%>"><%=agstrShimeOut(1,xIdx)%></td>
				</tr>
				<%
						xShiiresaki = agstrShimeOut(0,xIdx)
					end if
				next
				%>
				</table>
			</td>
		</tr>
		<%End If%>
		</table>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>


<%
'function afGetShimeTime(pKigyoCD,pTenpoCD,pShiireCD,pEigyoCD,pHaccyuday)
''************************************************************************
''*  関数名　　: afGetShimeTime
''*  版数　　　: 001
''*  機能概要　: 発注締時間取得
''*  引数　　　: pKigyoCD:企業CD, pTenpoCD:店舗CD
''*  引数　　　: pShiireCD:仕入先CD, pEigyoCD:営業所CD, pHaccyuday:発注日
''*  戻り値　　: 締時間 ,NO:ﾃﾞｰﾀ無し,空ﾃﾞｰﾀ時はｴﾗｰ
''*  備考　　　: ◆未使用◆
''*  更新履歴　: 2002/09/27 Ver 001 版数を001とする  by 山村
''************************************************************************
'Dim xTemp
'Dim xSql
'	
'	
'	'当日発注締時間の取得
'	xSql = " SELECT 発注締時間 FROM M_発注締時間" & _
'	       " WHERE (企業CD = " & pKigyoCD & " OR 企業CD = 0)" & _
'		   "   AND 仕入先CD = " & pShiireCD & " " & _
'		   "   AND (発注曜日 = " & WeekDay(pHaccyuday) & " OR 発注日 = '" & pHaccyuday & "')" & _
'		   "   AND (営業所CD = " & pEigyoCD & " OR 営業所CD = 0)" & _
'		   "   AND (店舗CD = " & pTenpoCD & " OR 店舗CD = 0)" & _
'		   "   AND 当日納品区分 = 0" & _
'		   " ORDER BY 発注曜日,店舗CD DESC,営業所CD DESC,企業CD DESC"
'	Select case cfGetSearchData(xSql,xTemp,false)
'	case SQL_DATA_NONE
'		xTemp = "NO"
'	case SQL_NG
'	'ｴﾗｰ
'		call csOutputLogTxt(err.number, "afGetShimeTime(meisai.asp):" & err.Description, "Error","ghf110")
'		xTemp = ""
'	end select
'	
'	afGetShimeTime = xTemp
'
'end function

'function afZero(xString)
''************************************************************************
''*  関数名　　: afZero() 
''*  版数　　　: 001
''*  機能概要　: ZEROｾｯﾄ
''*  引数　　　: 数値
''*  戻り値　　: 
''*  備考　　　:
''*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
''************************************************************************
'	if isNull(xString) or xString="" then
'		afZero=0
'	else
'		afZero=xString
'	end if
'	
'end function

%>
