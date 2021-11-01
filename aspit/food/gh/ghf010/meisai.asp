<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/16 Ver 001 版数を001とする  by 志藤
'*              : 2004/08/06 Ver 002 基点日設定追加対応  by toho大森
'*              : 2005/05/18 Ver 003 週間発注入力(メニュー計算)起動対応  by toho大森
'*              : 2005/06/13 Ver 004 基点日設定追加対応(翌日)  by toho大森
'*              : 2006/02/15 Rev 6.2.16 メニュー遷移制御機能を追加 by 安倍
'*              : 2007/05/10 Rev 7.5.10 発注ﾒﾆｭｰ表示変更対応 by 飯塚
'*              : 2009/03/03 Rev 9.3.3 発注分類表示順区分判定追加 閉店店舗対応 by 大庭
'*              : 2010/09/01 Rev 10.9.1 店舗検索機能追加、終了部門非表示対応、ユーザ単位での保存機能対応 by 山村
'*              : 2011/03/16 Rev 11.3.16 iPad/iPhone対応 by 神田
'*              : 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*              : Rev 11.11.8 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>

<%	
	'DB接続
	If cfConnectDatabase = False Then
		agintError = 99
		Call asErrorHTML
		Response.End()
	End If
	
	'メイン処理
	Call asMain
	
	'DB接続解除
	Call cfCloseDatabase
%>

<%	
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	aglngUserCd = Session("LogonID")	'ユーザID
	agintError  = 0						'エラーコード
	agstrPhase  = Request("hidPhase")	'フェイズ
	
	Select Case agstrPhase
		Case "1","2","3","4"	'入力
			'H_発注方法管理F更新
			if afDataKoushin_Common = false then
				if agintError <> 0 then
					'エラー画面へ
					call asErrorHTML
				end if
				exit sub
			end if
			'発注状況一覧orﾒﾆｭｰ別発注入力or食材別発注入力を開く
			Call asKekkaHTML_common(agstrPhase)
			exit sub
			
		Case Else	'初回時
			aglngKigyoCd = Session("wk_ComCD")	'企業CD
			aglngTenpoCd = Session("wk_BrcCD")	'店舗CD
	
			'表示データ取得
			if afGetData_Common() = false then
				if agintError <> 0 then
					'エラー画面へ
					call asErrorHTML
				end if
				exit sub
			end if

			' メニューボタン表示状態を取得
			If afGetPhaseCheck_Common = False Then
				if agintError <> 0 then
					call asErrorHTML
				end if
				exit sub
			End If
	End Select
	
	'HTML出力
	Call asMakeHTML	

End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  機能概要    : 表示配列のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/02/16 Ver 001 版数を001とする  by 志藤
'*              : 2005/06/13 Ver 004 基点日設定追加対応(翌日)  by toho大森
'*              : 2007/05/10 Rev 7.5.10 発注ﾒﾆｭｰ表示変更対応 by 飯塚
'*              : 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*              : 2012/06/11 Rev 12.6.11 部門をセーブしている際に発注分類が選択なししかでないバグ修正 by yamamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
	Dim xIdx
	Dim xStrJava
	
	'Onload時実行Javascriptをセット
	xStrJava = ""

	xStrJava = xStrJava & "csGetDayname();"
	'親子コンボより先に既定値セット 2012/06/11 --s by yamamura
	xStrJava = xStrJava & "KiteiSentaku();"
	If CStr(agintTenpoHonbuFlg) <> "1" Then
		xStrJava = xStrJava & "csChgSecondListValue(frmKoushin.selBunrui,frmKoushin.selBumon.selectedIndex,'" & agstrTenpoTbl(4,0) & "',false,true,valHBunrui,txtHBunrui,cntHBunrui);"
	Else
		xStrJava = xStrJava & "csChgSecondListValue(frmKoushin.selBumon,frmKoushin.selTenpo.selectedIndex," & agstrTenpoTbl(3,0) & ",false,false,valBumon,txtBumon,cntBumon);"
        xStrJava = xStrJava & "csChgThirdListValue(frmKoushin.selBunrui,frmKoushin.selTenpo.selectedIndex,frmKoushin.selBumon.selectedIndex,'" & agstrTenpoTbl(4,0) & "',false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);"
	End If

	'xStrJava = xStrJava & "KiteiSentaku();"
	
	Select Case Request("pPop")
	Case "1"
		xStrJava = xStrJava & "if (document.frmKoushin.hidBumonInputKbn.value!=1){alert('部門を指定して入力してください');}else{alert('部門名に全部門が選択された場合は、\n仕入先別発注入力以外は行えません');};frmKoushin.selBumon.focus();"
	Case "2"
		xStrJava = xStrJava & "alert('部門の登録数が１０個より多い場合は全部門入力できません。\n部門を指定して入力して下さい。');frmKoushin.selBumon.focus();"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%
Call asCreateSelectJavascript_Common()
%>
<%If CStr(agintTenpoHonbuFlg) <> "1" Then%>
<body OnLoad="<%=xStrJava%>">
<%Else%>
<body OnLoad="<%=xStrJava%>;" onunload="asWindowClose();">
<%End If%>

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMeisai" style="z-index:1;">

<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP align="center" valign="top">
		
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">

			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<%'店舗名%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="100px" nowrap align="left">
					<font color="white">店舗名</font>
				</td>
				
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="400px" nowrap>
					<%Call asHTMLSelectTenpo_Common("selTenpo", "width:300px;")%>
					<%If CStr(agintTenpoHonbuFlg) = "1" Then%>
					<input type="button" name="btnSearch" value="店舗検索" style="width:75px" onclick="asOpenTenpoSubWinS_ghf010('frmKoushin.selTenpo',<%=aglngKigyoCd%>);">
					<%End If%>
				</td>
			</tr>
			<%'部門名%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">部門名</font>
				</td>		
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<%Call asHTMLSelectBummon_Common("selBumon", "width:300px")%>
				</td>
			</tr>
			<%'発注分類設定%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">発注分類</font></td>		
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<select name="selBunrui" style="WIDTH:300px;"></select>
				</td>
			</tr>
			<%'科目指定%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">科目指定</font></td>		
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<select name="selKamoku" style="WIDTH: 300px">
						<option value="0" selected>指定なし</option>
						<%Call csMakeList(apstrKamokuTbl,0,1,null,false,apKamokuCnt)%>
					</select>
				</td>
			</tr>	
			<%'発注日%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">発注想定日</font></td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<select id="idSelYear" name="selYear" style="WIDTH: 60px" onchange="csGetDayname();">
						<%For xIdx=CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) To CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) + 1%>
						<option value="<%= xIdx%>" <%If CStr(xIdx)=Left(agstrHacchuDay,4) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>年
					<select id="idSelMonth" name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();">
						<%For xIdx=1 to 12%>
						<option value="<%= Right("0" & xIdx,2)%>" <%If CInt(xIdx)=CInt(mid(agstrHacchuDay,6,2)) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>月
					<select id="idSelDay" name="selDay" style="WIDTH: 40px" onchange="csGetDayname();">
						<%For xIdx=1 to 31%>
						<option value="<%= Right("0" & xIdx,2)%>" <%If CInt(xIdx)=CInt(right(agstrHacchuDay,2)) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>日
					<font id="WeekName"></font>&nbsp;
					<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
					 onclick="csSetCalender('idSelYear','idSelMonth','idSelDay','発注想定日',null,csGetDayname,'<%=CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4))%>','<%=(CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) + 1)%>',0,200);">
				</td>
			</tr>
			<%'切替曜日%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">切替曜日</font>
				</td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<%Call asHTMLSelectKirikaeYobi_Common("selChangeYoubi", "width:40px")%>
				</td>
			</tr>
			<%'基点曜日%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="100px" height="20px" nowrap align="left">
					<font color="white">基点曜日</font>
				</td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="20px" width="400px" nowrap>
					<%Call asHTMLSelectKitenYobi_Common("selBaseYoubi", "width:65px;")%>
				</td>
			</tr>
			<%'発注区分%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">発注区分</font>
				</td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<input type="checkbox" name="chkJisseki">前週実績表示
				</td>
			</tr>
			<%'初期表示%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap align="left">
					<font color="white">初期表示</font>
				</td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<input type="checkbox" name="chkSyokiHyoji">自動表示しない (明細表示)
				</td>
			</tr>
			<%'ﾒﾆｭｰ表示%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="100px" height="20px" nowrap align="left">
					<font color="white">ﾒﾆｭｰ表示</font>
				</td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="400px" NOWRAP>
					<input type="checkbox" name="chkMenuHyoji">ﾒﾆｭｰ分表示
				</td>
			</tr>
			<%'内容ｾｰﾌﾞ%>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="100px" height="20px" nowrap align="left">
					<font color="white">内容ｾｰﾌﾞ</font>
				</td>	
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="400px" NOWRAP>
					<input type="checkbox" name="chkSave">通常発注方法として登録
				</td>
			</tr>
			</table>
		
			<table WIDTH="25px" HEIGHT="250px" ALIGN="center" BORDER="0" CELLSPACING="5" CELLPADDING="8">
			<tr>
				<%'M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)%>
				<%If agPhaseCheckArray(0) <> 1 or cint(agPhaseCheckArray2(0)) = 1 Then %>
				<td NOWRAP align="center" valign="top">
					<input type="button" value="仕入先別発注入力" name="btnShiiresaki" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(afChkBumon(1)){if(csChkDate()){frmKoushin.hidPhase.value=1;frmKoushin.submit();}}">
				</td>
				<%End If%>
				<%'M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)%>
				<%If agPhaseCheckArray(1) <> 1 or cint(agPhaseCheckArray2(1)) = 1 Then %>
				<td NOWRAP align="center" valign="top">
					<input type="button" value="食材別発注入力" name="btnSyokuzai" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(afChkBumon(0)){if(csChkDate()){frmKoushin.hidPhase.value=3;frmKoushin.submit();}}">
				</td>
				<%End If %>
				<%' M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)%>
				<%If agPhaseCheckArray(2) <> 1 or cint(agPhaseCheckArray2(2)) = 1 Then%>
				<td NOWRAP align="center" valign="top">
					<%If CStr(agintTenpoHonbuFlg) = "1" Then%>
					<input type="button" value="週間発注入力" name="btnSyokuzai" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(afChkBumon(0)){if(csChkDate()){frmKoushin.hidPhase.value=4;frmKoushin.hidTenpoNm.value=frmKoushin.selTenpo[frmKoushin.selTenpo.selectedIndex].text;frmKoushin.submit();}}">
					<%Else%>
					<input type="button" value="週間発注入力" name="btnSyokuzai" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(afChkBumon(0)){if(csChkDate()){frmKoushin.hidPhase.value=4;frmKoushin.hidTenpoNm.value='<% = agstrTenpoTbl(1,0) %>';frmKoushin.submit();}}">
					<%End If%>
				</td>
				<%End If%>
				<%' M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)%>
				<%If agPhaseCheckArray(3) <> 1 or cint(agPhaseCheckArray2(3)) = 1 Then%>
				<td NOWRAP align="center" valign="top">
					<input type="button" value="ﾒﾆｭｰ食材計算" name="btnMenu" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(afChkBumon(0)){if(csChkDate()){frmKoushin.hidPhase.value=2;frmKoushin.submit();}}">
				</td>
				<%End If %>
			</tr>
			</table>
			<%
			'******* 持っていくデータ ************************************************************************
			'フェイズ,企業CD,店舗CD,部門CD,発注分類CD発注日,発注区分,内容ｾｰﾌﾞ,本部or店舗
			'*************************************************************************************************
			%>
			<input type="hidden" name="hidPhase">
			<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
			<input type="hidden" name="hidTenpoHonbuFlg" value="<% = agintTenpoHonbuFlg %>">
			<input type="hidden" name="selTempDummy">
			<input type="hidden" name="hidTenpoNm">
			<input type="hidden" name="hidSyokiHyoji">
			<input type="hidden" name="hidMenuHyoji">
			<input type="hidden" name="hidIchiranTime" value="<%=cfSetDatetime()%>">
<%		' --- add sta Rev 11.9.20 --- %>
			<input type="hidden" name="hidBumonInputKbn">
<%		' --- add end Rev 11.9.20 --- %>	
		</form>
	</td>
</tr>
</table>

</div>
	
</body>
<script Language="JavaScript">
<!--
//規定データ選択設定
wkSyokiHyojiTbl = new Array;
for (i=0;i < 9;i++){wkSyokiHyojiTbl[i] = new Array;}
<%For xIdx = 0 To UBound(agstrTenpoTbl, 2)%>
wkSyokiHyojiTbl[0][<%= xIdx%>] =  <%= agstrTenpoTbl(0,xIdx)%>;			//店舗CD
wkSyokiHyojiTbl[1][<%= xIdx%>] =  <%= agstrTenpoTbl(3,xIdx)%>;			//部門CD
wkSyokiHyojiTbl[2][<%= xIdx%>] = '<%= agstrTenpoTbl(4,xIdx)%>';			//発注分類CD
wkSyokiHyojiTbl[3][<%= xIdx%>] =  <%= agstrTenpoTbl(5,xIdx)%>;			//発注区分
wkSyokiHyojiTbl[4][<%= xIdx%>] =  <%= agstrTenpoTbl(7,xIdx)%>;			//初期表示
wkSyokiHyojiTbl[5][<%= xIdx%>] =  <%= CInt(agstrTenpoTbl(9,xIdx))%>;	//基点曜日
wkSyokiHyojiTbl[6][<%= xIdx%>] =  <%= CInt(agstrTenpoTbl(10,xIdx))-1%>; //切替曜日
wkSyokiHyojiTbl[7][<%= xIdx%>] =  <%= agstrTenpoTbl(11,xIdx)%>;			//ﾒﾆｭｰ表示
wkSyokiHyojiTbl[8][<%= xIdx%>] =  <%= agstrTenpoTbl(12,xIdx)%>;			//部門別入力区分
<%Next%>

//規定選択
function KiteiSentaku()
{
	var selectFlg;
	var SyokiTenpoCd='';

	document.frmKoushin.chkJisseki.checked    = false;
	document.frmKoushin.chkSyokiHyoji.checked = false;
	document.frmKoushin.chkMenuHyoji.checked  = false;
	
	for (i=0; i < <% = xIdx %>; i++){
		SyokiTenpoCd = '' + wkSyokiHyojiTbl[0][i]
		
		switch(SyokiTenpoCd.length){
			case 1:SyokiTenpoCd = '000' + SyokiTenpoCd;break;
			case 2:SyokiTenpoCd = '00' + SyokiTenpoCd;break;
			case 3:SyokiTenpoCd = '0' + SyokiTenpoCd;break;
			case 4:SyokiTenpoCd = '' + SyokiTenpoCd;break;
		}

		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			for (j=0; j < document.frmKoushin.selBumon.length; j++){
				if (wkSyokiHyojiTbl[1][i] == document.frmKoushin.selBumon.options[j].value){
				// --- upd sta Rev 11.9.20 ---
					// document.frmKoushin.selBumon.selectedIndex = j;
					if (wkSyokiHyojiTbl[1][i] == 0){
						if(wkSyokiHyojiTbl[8][i] == '1') {
							//部門CDが0で部門別入力区分が1の場合、「全部門」を選択
							document.frmKoushin.selBumon.selectedIndex = j;
						} else {
							document.frmKoushin.selBumon.selectedIndex = 0;
						}
					} else {
						document.frmKoushin.selBumon.selectedIndex = j;
					}
				// --- upd end Rev 11.9.20 ---
				}
			}
			
			// --- add sta Rev 11.9.20 ---
			// 部門別入力区分を隠し項目にセット
			document.frmKoushin.hidBumonInputKbn.value = wkSyokiHyojiTbl[8][i];
			// --- add end Rev 11.9.20 ---
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			for (j=0; j < document.frmKoushin.selBunrui.length; j++){
				if (wkSyokiHyojiTbl[2][i] == document.frmKoushin.selBunrui.options[j].value){
					document.frmKoushin.selBunrui.selectedIndex = j;
				}
			}
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			if (wkSyokiHyojiTbl[3][i] == 1){
				document.frmKoushin.chkJisseki.checked = true;
			}
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			if (wkSyokiHyojiTbl[4][i] == 1){
				document.frmKoushin.chkSyokiHyoji.checked = true;
			}
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			document.frmKoushin.selBaseYoubi.value = wkSyokiHyojiTbl[5][i];
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			document.frmKoushin.selChangeYoubi.selectedIndex = wkSyokiHyojiTbl[6][i];
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			if (wkSyokiHyojiTbl[7][i] == 1){
				document.frmKoushin.chkMenuHyoji.checked = true;
			}
		}
	}
}

//部門ﾁｪｯｸ
function afChkBumon(jFlg){
	
	//H_発注方法管理F.部門別入力区分=1(全部門)かつ部門が全て終了している場合、
	//全部門選択状態になっているバグを修正
	asChgBumonSelect();
	
	if (frmKoushin.chkSave.checked==false){
		if (frmKoushin.selBumon.length!=1){
			if (frmKoushin.selBumon.selectedIndex==0){
				alert('部門を指定して入力してください');
				frmKoushin.selBumon.focus();
				return false;
			}
		}
	}
	
// --- add sta Rev 11.9.20 ---
	// 仕入先発注以外で「全部門」が選択されている場合、エラー
	if (jFlg == 0 && document.frmKoushin.hidBumonInputKbn.value == 1)
	{
		alert('部門名に全部門が選択された場合は、\n仕入先別発注入力以外は行えません');
		frmKoushin.selBumon.focus();
		return false;
	}
// --- add end Rev 11.9.20 ---

	return true;
}

//曜日名取得
function csGetDayname(){
	<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}

//発注日日付チェック&部門,発注分類が選択無しだったらNOSELECTを0に変換
function csChkDate(){
	<% csChkDate "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay" %>
	//デフォルトより過去は禁止
	var FromDate=<% = left(agstrHacchuDay,4) & mid(agstrHacchuDay,6,2) & right(agstrHacchuDay,2) %>;
	var ToDate=frmKoushin.selYear.value + frmKoushin.selMonth.value + frmKoushin.selDay.value;
	if (eval(FromDate) > eval(ToDate)){
		alert("過去の発注日は入力できません");
		return false;
	}
	<%'店舗起動OR本部起動
	if cstr(agintTenpoHonbuFlg) = "1" then
	'本部起動%>
		frmKoushin.hidTenpoHonbuFlg.value = frmKoushin.selTenpo.value.slice(frmKoushin.selTenpo.value.length-1,frmKoushin.selTenpo.value.length)
		xTemp = frmKoushin.selTenpo.value.slice(0,frmKoushin.selTenpo.value.length-1)
		frmKoushin.selTempDummy.value = xTemp
	<%else%>
		frmKoushin.selTempDummy.value = frmKoushin.selTenpo.value
	<%end if%>
	if (frmKoushin.selBumon.value == 'NOSELECT'){
		frmKoushin.selBumon.value = 0;}
	if (frmKoushin.selBunrui.value == 'NOSELECT'){
		frmKoushin.selBunrui.value = 0;}
	if (frmKoushin.selBunrui.value == 0 || frmKoushin.chkSyokiHyoji.checked == true){
		frmKoushin.hidSyokiHyoji.value = 1;
	}else{
		frmKoushin.hidSyokiHyoji.value = 0;}
return true;
}

function asOpenTenpoSubWinS_ghf010(apstrTenpo,apstrKigyo){
	var url
	var option

	url = 'tenpo_heiten/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

var subWin;
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

// --- add sta Rev 11.9.20 ---
function asChgBumonSelect()
{
	var jSelIdx;
	var jSelText;
	
	for (i=0; i < <% = xIdx %>; i++){
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			// 選択部門名が「全部門」の場合、隠し項目にフラグ１を立てる
			jSelIdx = document.frmKoushin.selBumon.selectedIndex;
			jSelText = document.frmKoushin.selBumon[jSelIdx].text;
			if (jSelText == '全部門'){
				document.frmKoushin.hidBumonInputKbn.value = '1';
			} else {
				document.frmKoushin.hidBumonInputKbn.value = '0';
			}
		}
	}
}
// --- add end Rev 11.9.20 ---

//-->
</script>
</html>
<%	
End sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/15 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = agintError %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
