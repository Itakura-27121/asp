<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: GBR040をコピー(FC対応)
'*  更新履歴　	  : 2005/04/14 Ver 1.0.0 by nishimura
'*                : 2006/05/26 Rev 6.5.30 検索条件の追加(部署、管理区分、表示所属)
'*          　　　: 2007/08/06 Rev 7.8.6 ｢日付範囲指定｣の機能追加 by 大庭
'*                : 2008/06/18 Rev 8.6.18 日付範囲指定時の範囲判定不具合を修正 by 安倍
'*                : 2009/01/22 Rev 9.1.13 応援入力支援機能追加 by 北原
'*                : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビューボタン押下時チェック
function afNengetuChk()
{
	if (frmKensaku.hidHizukePhase.value == 0){
	//(月度指定時）
		var xDate;
		xDate = frmKensaku.Taisho_Year.value + '/' + frmKensaku.Taisho_Month.value;
		if (frmKensaku.hidMonth.value<xDate){
			alert("未来データの入力はできません");
			return false;
		}
		return true;

	}else{

	//(日付範囲指定時）
		var xStartDate = new Date(frmKensaku.selHizuke_StartY.value + '/' + frmKensaku.selHizuke_StartM.value + '/' + frmKensaku.selHizuke_StartD.value)
		var xEndDate = new Date(frmKensaku.selHizuke_EndY.value + '/' + frmKensaku.selHizuke_EndM.value + '/' + frmKensaku.selHizuke_EndD.value)
		var xhidDate = frmKensaku.hidDate.value
		var xToday = new Date(parseFloat(xhidDate.substr(0,4)),parseFloat(xhidDate.substr(5,2)),parseFloat(xhidDate.substr(8,2)) )

		//日付妥当性チェック(開始日)
		<% csChkDate "frmKensaku.selHizuke_StartY","frmKensaku.selHizuke_StartM","frmKensaku.selHizuke_StartD" %>
		                 // (終了日)
		<% csChkDate "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>

		//開始日 <= 終了日
		<% csDatecompare "frmKensaku.selHizuke_StartY", "frmKensaku.selHizuke_StartM", "frmKensaku.selHizuke_StartD", _
					 "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>
		//終了日 <= 本日	
		if (xEndDate > xToday){
			alert("未来データの入力はできません");
			return false;
		}
			
		//開始日～終了日は１ヶ月以下
		xStartDate.setMonth(xStartDate.getMonth()+1);
		xStartDate.setDate(xStartDate.getDate()-1);
		if ((xStartDate<xEndDate)==true){
			alert("設定可能な日付の範囲を超えています。");
			return false;
		}		
		return true;		
	}
}
//クッキー取得、ラジオボタンセット
function asjSetRdo(){
	var xRdoVal
	xRdoVal = csGetCookie("RdoVal_gbr042");
	if (xRdoVal==""){xRdoVal=0}
	frmKensaku.rdoHizuke[xRdoVal].checked = true
	frmKensaku.hidHizukePhase.value = xRdoVal
	
	if(frmKensaku.hidHizukePhase.value == 1){
		asjSetHizuke();
		afGetYoubi_Start();
		afGetYoubi_End();
	}else{
		asjSetGatsudo();
	}
}
//クッキー設定
function asjSetCookie(){
	csSetCookie("RdoVal_gbr042",frmKensaku.hidHizukePhase.value);
}
//-->
</script>

</head>

<%
call csGetCookie
call csSetCookie
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim agstrToday					'当日度
Dim apstrStartDay               '月度開始日
Dim apstrEndDay					'月度終了日
Dim apintStartY					'月度開始日（年）
Dim apintStartM					'月度開始日（月）
Dim	apintStartD					'月度開始日（日）

'FC対応-sta →→→→→→→→→→→→→→→→→→→
'◆ 変数宣言 ◆
Dim apFcZerKigyoCd		'FCｻﾞｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim apstrSysDate			'システム日付
Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim agintTenpoCnt			'店舗数
Dim agstrTenpoInf()			'店舗M
Dim aglngBusyoCnt			'部署検索結果件数
Dim agstrBusyoData()		'部署検索結果
Dim agstrBusyoResult		'部署検索結果ﾌﾗｸﾞ
Dim aglngKanriKubunCnt		'管理区分検索結果件数
Dim agstrKanriKubunData()	'管理区分検索結果
Dim agstrKanriKubunResult	'管理区分検索結果ﾌﾗｸﾞ

dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
'←←←←←←←←←←←←←←←←←←← FC対応-end
Dim apstrBaseDate               '閉店非表示基点日

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*            : 2007/08/06 Rev 7.8.6 ｢日付範囲指定｣の機能追加 by 大庭
'************************************************************************

	'ログイン情報から企業CDを変数に格納
	apFcZerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'DB接続
	if Not(cfConnectDatabase) then
		agintError = 99
		call asErrorHTML()
		exit sub
	end if

	'FCｻﾞｰ企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if

	' 部署を検索してデータを取得
	If afGetBusyo() = False Then
		Call cfCloseDatabase
		Exit Sub
	End If

	' 管理区分を検索してデータを取得
	If afGetKanriKubun() = False Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_勤怠基本より、日付指定のデフォルト値を取得（M_勤怠基本に情報がある場合のみ）
	If afGetSimebi() = False Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 大谷
'*            : 2007/08/06 Rev 7.8.6 ｢日付範囲指定｣の機能追加 by 大庭
'*            : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応、企業選択なしのとき、店舗･部署･管理区分を全件表示する By 大庭
'************************************************************************
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay

	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,2,3,1,2)	'Java配列セット
	call csChgSecondListValue
	' 企業 - 部署セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo2"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo2"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo2"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	Call csMoveArray(agstrBusyoData, cgintSecond)
	Call csMakeSecondArray(agstrBusyoResult, aglngKigyoCnt, 2, 0, 1, 2)
	call csChgSecondListValue
	' 企業 - 管理区分セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo3"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo3"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo3"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	Call csMoveArray(agstrKanriKubunData, cgintSecond)
	Call csMakeSecondArray(agstrKanriKubunResult, aglngKigyoCnt, 2, 0, 1, 2)
	call csChgSecondListValue
	
	agstrSysDate = DateAdd("d", -1, DateAdd("m", 1, apstrDefDay))

	'年度指定時　デフォルト値
	apintYear = CInt(DatePart("yyyy", apstrDefMonth))
	apintMonth = CInt(DatePart("m", apstrDefMonth))
	
	'日付範囲指定時　開始日デフォルト値
	apintStartY = cint(DatePart("yyyy",apstrStartDay))
	apintStartM = cint(DatePart("m",apstrStartDay))
	apintStartD= cint(DatePart("d",apstrStartDay))

	'システム日付
	agstrToday = apstrDefDay

%>

	<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
	              csChgSecondListValue(frmKensaku.selBusyo,0,null,false,true,valTenpo2,txtTenpo2,cntTenpo2);
				  csChgSecondListValue(frmKensaku.selKanriKubun,0,null,false,true,valTenpo3,txtTenpo3,cntTenpo3);
				  asjSetRdo();"
		  onunload="afjWinClose();">
	
	<form action="../gbr040/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr>
		<td>
			<!--検索条件-->
			<table ALIGN="center" WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
					bordercolor="<% = WORK_TABLE_BORDERCOLOR %>"
					bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>"
					bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td WIDTH="60px" bgcolor="<% = WORK_TABLE_TITLE %>">
						<font color="white">日付指定</font>
					</td>
					<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
						<input type="radio" name="rdoHizuke" value="1" checked onclick="asjSetGatsudo();">月度指定
						<input type="radio" name="rdoHizuke" value="2" onclick="asjSetHizuke();afGetYoubi_Start();afGetYoubi_End();">日付範囲指定
					</td>
					<td align="center" bgcolor="<%=WORK_TABLE_FIELD%>">
						<input align="center" type="button" width="120px" value="入力リセット" name="btnReset"
						 onclick="reset();asjSetGatsudo();asjSetRdo();
								csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
								csChgSecondListValue(frmKensaku.selBusyo,0,null,false,true,valTenpo2,txtTenpo2,cntTenpo2);
								csChgSecondListValue(frmKensaku.selKanriKubun,0,null,false,true,valTenpo3,txtTenpo3,cntTenpo3); 
								afjWinClose();return false;">
					</td>
				</tr>
				<tr>
					<td WIDTH="60px" bgcolor="<% = WORK_TABLE_TITLE %>">
						<div id="divTitleHtml"></div>	
					</td>
					<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
						<div id="divNenHtml"></div>
					</td>
				</tr>
				<tr>
					<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
						<font color="white">企業名(E)</font>
					</td>
					<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
						<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
							 onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
							           csChgSecondListValue(frmKensaku.selBusyo,this.selectedIndex,null,false,true,valTenpo2,txtTenpo2,cntTenpo2);
							           csChgSecondListValue(frmKensaku.selKanriKubun,this.selectedIndex,null,false,true,valTenpo3,txtTenpo3,cntTenpo3);
							           afjWinClose();">
<%							call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>						</select>
					</td>
				</tr>

				<tr height="22px"> 
					<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>>
						<font color=white>店舗名</font>
					</td> 
					<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> colspan="2">
						<select name="selTenpo" style="WIDTH:100%" multiple size="3">
<%							call csMakeList(apstrTenpoData,1,2,null,true,agintTenpoCnt)
%>						</select>
					</td>
					<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" align="center" >
						<input type ="button" value="店舗検索" name="btnTenpoSubWin" onclick="asOpenTenpoSubWinS_multiChk()">
					</td>					
				</tr>
				<tr height="22px">
					<td width="60px" nowrap bgcolor="<%= WORK_TABLE_TITLE %>">
						<font color="white">部署名</font>
					</td>
					<td bgcolor="<%= WORK_TABLE_FIELD %>">
						<select name="selBusyo" style="WIDTH:100%" multiple="3">
<%							Call csMakeList(agstrBusyoData, 1, 2, null, true, aglngBusyoCnt)
%>						</select>
					</td>
					<td width="60px" nowrap bgcolor="<%= WORK_TABLE_TITLE %>">
						<font color="white">管理区分</font>
					</td>
					<td  bgcolor="<%= WORK_TABLE_FIELD %>">
						<select name="selKanriKubun" style="WIDTH :100%" multiple="3">
<%							Call csMakeList(agstrKanriKubunData, 1, 2, null, true, aglngKanriKubunCnt)
%>						</select>
					</td>
				</tr>

				<tr height="22px">
					<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
						<font color="white">従業員区分</font>
					</td>
					<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
						<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
						<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
						<input type="radio" name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
						<input type="hidden" name="rdoJugyoin" value="2">
					</td>
					<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
						<font color="white">表示所属</font>
					</td>
					<td nowrap bgcolor="<%= WORK_TABLE_FIELD %>">
						<input type="radio" name="rdoHyoujiSyozoku" value="0">現所属
						<input type="radio" name="rdoHyoujiSyozoku" value="1" checked>入力実績
					</td>
				</tr>
				<%'2009/01/14 add start by kita%>
				<tr height="22px">
					<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
					<font color="white">応援</font></td>
					<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
						<input type="radio" name="rdoOuen" value="0" onclick="hidOuen.value=this.value" checked>応援表示無し
						<input type="radio" name="rdoOuen" value="1" onclick="hidOuen.value=this.value">応援表示有り
						<input type="hidden" name="hidOuen" value="0"></td>
				</tr>
				<%'2009/01/14 add end by kita%>
				<tr height="22px">
					<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
						<font color="white">ｿｰﾄ(改頁)順</font>
					</td>
					<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
						<select name="selSort" style="WIDTH: 468px">
							<option selected value="0">0:店舗(改頁), 従業員区分</option>
							<option value="1">1:店舗(改頁), 従業員コード</option>
							<option value="2">2:店舗, 部署(改頁), 従業員区分</option>
							<option value="3">3:店舗, 部署(改頁), 従業員コード</option>
							<option value="4">4:店舗, 部署, 管理区分(改頁), 従業員区分</option>
							<option value="5">5:店舗, 部署, 管理区分(改頁), 従業員コード</option>
						</select>
					</td>
				</tr>
			</table>
		</td>
	</tr>
	</table>

	<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
	<input type="hidden" name="hidTenpoKbn" value="1">		<!-- 勤怠一覧表(FCジー)機能はFCジー企業の本部のみに有効 -->
	<input type="hidden" name="hidMonth" value="<%=apstrDefMonth%>"> 
	<input type="hidden" name="hidScreenId" value="2">
	<input type="hidden" name="hidHizukePhase">
	<input type="hidden" name="hidDate"  value="<%=agstrToday%>">

	</form>
	
	
	<script Language="JavaScript">
	<!--
	
	//月度指定選択時innerHTMLセット
	function asjSetGatsudo(){
		var xHtml		
		xHtml= "<font color='white'>年月</font>"
		JavaScript:document.getElementById("divTitleHtml").innerHTML = xHtml;
		
		//年	
		xHtml= "<select size='1' name='Taisho_Year' style='HEIGHT: 20px; WIDTH: 55px'>"
		<% for aplngIdx = apintYear-2 to  apintYear+1 %>
			<% if (aplngIdx = apintYear) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<% else %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>			
		<% next%>
		xHtml= xHtml + "</select> 年 "
		//月
		xHtml= xHtml + "<select size='1' name='Taisho_Month' style='HEIGHT: 20px; WIDTH: 40px'>"
		<% for aplngIdx = 1 to  12 %>
			<% if (aplngIdx = apintMonth) then %>
				xHtml= xHtml + "<option value='<%=right("00" & aplngIdx,2)%>' selected><%=aplngIdx%></option>"
			<% else %>
				xHtml= xHtml + "<option value='<%=right("00" & aplngIdx,2)%>'><%=aplngIdx%></option>"
			<% end if %>
		<% next %>
		xHtml= xHtml + "</select> 月度"
			
		JavaScript:document.getElementById("divNenHtml").innerHTML = xHtml;
		document.frmKensaku.hidHizukePhase.value = 0;
	}
	
	//日付範囲指定選択時innerHTMLセット
	function asjSetHizuke(){
		var xHtml
		xHtml= "<font color='white'>年月日</font>"
		JavaScript:document.getElementById("divTitleHtml").innerHTML = xHtml;
		
		//日付指定　開始日　(デフォルト：月度開始日)
		//年
		xHtml= "<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>"
		<% for aplngIdx = apintStartY - 2 to  apintStartY + 1	%>
			<% if (aplngIdx = apintStartY ) then	%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 年 "
		//月
		xHtml= xHtml + "<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>"
		<% for aplngIdx = 1 to 12	%>
			<% if (aplngIdx = apintStartM ) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 月 "		
		//日
		xHtml= xHtml + "<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>"
		<% for aplngIdx = 1 to 31 %>
			<% if (aplngIdx = apintStartD ) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 日<font id='idYoubi_Start'></font> ～ "
					
		//日付指定  終了日 (デフォルト：システム日付)
		//年
		xHtml= xHtml + "<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>"
		<% for aplngIdx = datepart("yyyy",agstrToday)-2 to  datepart("yyyy",agstrToday)+1	%>
			<% if (aplngIdx = datepart("yyyy",agstrToday)) then	%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 年 "
		//月
		xHtml= xHtml + "<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>"
		<% for aplngIdx = 1 to 12	%>
			<% if (aplngIdx = datepart("m",agstrToday)) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 月 "		
		//日
		xHtml= xHtml + "<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>"
		<% for aplngIdx = 1 to 31 %>
			<% if (aplngIdx = datepart("d",agstrToday)) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 日<font id='idYoubi_End'></font>"			
	
		JavaScript:document.getElementById("divNenHtml").innerHTML = xHtml;
		document.frmKensaku.hidHizukePhase.value = 1;
	}
	
	//開始日 曜日セット
	function afGetYoubi_Start()
	{
		<% csGetDayname "document.frmKensaku.selHizuke_StartY", _
						"document.frmKensaku.selHizuke_StartM", _
						"document.frmKensaku.selHizuke_StartD","idYoubi_Start" %>
	}
	//終了日 曜日セット
	function afGetYoubi_End()
	{
		<% csGetDayname "document.frmKensaku.selHizuke_EndY", _
						"document.frmKensaku.selHizuke_EndM", _
						"document.frmKensaku.selHizuke_EndD","idYoubi_End" %>
	}

	//店舗検索ｻﾌﾞｳｲﾝﾝﾄﾞｳOPEN	
	function asOpenTenpoSubWinS_multiChk(){

		var jKigyoCd
		switch(Number(frmKensaku.selKigyoList.value)){
		case -99:
			jKigyoCd='';
			break;
		default:
			jKigyoCd=frmKensaku.selKigyoList.value;
			break;
		}

		csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=apFcZerKigyoCd%>,'<%=apstrStartDay%>',0,2,jKigyoCd,undefined,12)
	}
	//店舗検索ウィンドウclose
	function afjWinClose(){
		if(window.subWin){
			window.subWin.close();
		}
	}	
//-->
	</script>
	</body>

	</html>
<%
	'複数店舗選択用ｻﾌﾞｳｨﾝﾄﾞｳOPEN関数書き出し
	call csOpenTenpoSubWinS_multiChk()

End Sub
%>

<%
function afGetSimebi()
'************************************************************************
'*  関数名　　: function afGetSimebi() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の締め日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:	M_勤怠基本に情報がある場合は、日付指定の初期値にセット
'*				（情報がない場合はM_企業より取得したものを使用）
'*  更新履歴　: 2001/08/24 Ver 001 版数を001とする  by 林田
'*            : 2007/08/06 Rev 7.8.6 ｢日付範囲指定｣の機能追加 by 大庭
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay

	afGetSimebi = false
	
	agstrSql = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & apFcZerKigyoCd
	select case cfMkArraySearchData(agstrSql,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSimebi(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gbr042")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		afGetSimebi = true
		exit function
	end select

	apstrTempDay=cfSetDatetime

	'M_勤怠基本に情報がある場合は、デフォルト使用値を上書き
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),apstrDefMonth)	'月度取得
	call csGetGetudoDate(apstrDefMonth,apstrTemp(0,0),apstrTemp(1,0),apstrStartDay,apstrEndDay) '月度開始日を取得
		
	afGetSimebi = true
	
End function
%>

<%
Function afGetBusyo()
'************************************************************************
'*  関数名　　: Sub afGetBusyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/26 Rev 6.5.30 新規作成 by 安倍
'*            : 2009/06/11 Ver 9.6.11 企業選択なしのとき、店舗･部署･管理区分を全件表示するよう修正 By 大庭
'************************************************************************
	Dim xSql

	afGetBusyo = False

'	xSql = "select 0 as 企業CD, M_部署.部署CD, M_部署.部署名称 "
'	xSql = xSql & " from M_部署 "
'	xSql = xSql & " where M_部署.企業CD = " & apFcZerKigyoCd
'	xSql = xSql & " union select M_部署.企業CD, M_部署.部署CD, M_部署.部署名称 "
'	xSql = xSql & " from M_部署 inner join M_店舗 on "
'	xSql = xSql & " 	M_部署.企業CD = M_店舗.企業CD "
'	xSql = xSql & " where M_店舗.FCｻﾞｰ企業CD = " & apFcZerKigyoCd
'	xSql = xSql & " and M_店舗.店舗区分 = 0 "
'	xSql = xSql & " order by 1, 2 "


	xSql = " select case when M_部署.企業CD= " & apFcZerKigyoCd & " then 0 else M_部署.企業CD end as 企業CD, M_部署.部署CD, M_部署.部署名称, "
	xSql = xSql & " case when M_部署.企業CD= " & apFcZerKigyoCd & " then 0 else M_部署.企業CD end as ソート用"
	xSql = xSql & " from M_部署 inner join M_店舗 on "
	xSql = xSql & " 	M_部署.企業CD = M_店舗.企業CD "
	xSql = xSql & " where (M_部署.企業CD= " & apFcZerKigyoCd & " or M_店舗.FCｻﾞｰ企業CD = " & apFcZerKigyoCd & ")"
	xSql = xSql & " and M_店舗.店舗区分 = 0 "
	'企業選択なし用SELECT
	xSql = xSql & " union select -99 as 企業CD, M_部署.部署CD, M_部署.部署名称, "
	xSql = xSql & " case when M_部署.企業CD= " & apFcZerKigyoCd & " then 0 else M_部署.企業CD end as ソート用"
	xSql = xSql & " from M_部署 inner join M_店舗 on "
	xSql = xSql & " 	M_部署.企業CD = M_店舗.企業CD "
	xSql = xSql & " where (M_部署.企業CD= " & apFcZerKigyoCd & " or M_店舗.FCｻﾞｰ企業CD = " & apFcZerKigyoCd & ")"
	xSql = xSql & " and M_店舗.店舗区分 = 0 "
	xSql = xSql & " order by 1, 4, 2 "

	agstrBusyoResult = cfMkArraySearchData(xSql, aglngBusyoCnt, agstrBusyoData, false)
	Select Case agstrBusyoResult
		Case SQL_NG
			call csOutputLogTxt(err.number, "afGetBusyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr042")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			aglngBusyoCnt = 0
	End Select

	afGetBusyo = True
	Exit Function
End Function
%>

<%
Function afGetKanriKubun()
'************************************************************************
'*  関数名　　: Sub afGetKanriKubun() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の管理区分データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/26 Rev 6.5.30 新規作成 by 安倍
'*            : 2009/06/11 Ver 9.6.11 企業選択なしのとき、店舗･部署･管理区分を全件表示するよう修正 By 大庭
'************************************************************************
	Dim xSql

	afGetKanriKubun = False

'	xSql = "select 0 as 企業CD, M_管理区分.管理区分CD, M_管理区分.管理区分名称 "
'	xSql = xSql & " from M_管理区分 "
'	xSql = xSql & " where M_管理区分.企業CD = " & apFcZerKigyoCd
'	xSql = xSql & " union select M_管理区分.企業CD, M_管理区分.管理区分CD, M_管理区分.管理区分名称 "
'	xSql = xSql & " from M_管理区分 inner join M_店舗 on "
'	xSql = xSql & " 	M_管理区分.企業CD = M_店舗.企業CD "
'	xSql = xSql & " where M_店舗.FCｻﾞｰ企業CD = " & apFcZerKigyoCd
'	xSql = xSql & " and M_店舗.店舗区分 = 0 "
'	xSql = xSql & " order by 1, 2 "
	
	
	xSql = " select case when M_管理区分.企業CD = " & apFcZerKigyoCd & " then 0 else M_管理区分.企業CD end as 企業CD"
	xSql = xSql & ",M_管理区分.管理区分CD, M_管理区分.管理区分名称 "
	xSql = xSql & ",case when M_管理区分.企業CD = " & apFcZerKigyoCd & " then 0 else M_管理区分.企業CD end as ソート用"
	xSql = xSql & " from M_管理区分 inner join M_店舗 on "
	xSql = xSql & " 	M_管理区分.企業CD = M_店舗.企業CD "
	xSql = xSql & " where (M_管理区分.企業CD = " & apFcZerKigyoCd & " or M_店舗.FCｻﾞｰ企業CD = " & apFcZerKigyoCd & ")"
	xSql = xSql & " and M_店舗.店舗区分 = 0 "
	'企業選択なし用SELECT	
	xSql = xSql & " union select -99 as 企業CD"
	xSql = xSql & ",M_管理区分.管理区分CD, M_管理区分.管理区分名称 "
	xSql = xSql & ",case when M_管理区分.企業CD = " & apFcZerKigyoCd & " then 0 else M_管理区分.企業CD end as ソート用"
	xSql = xSql & " from M_管理区分 inner join M_店舗 on "
	xSql = xSql & " 	M_管理区分.企業CD = M_店舗.企業CD "
	xSql = xSql & " where (M_管理区分.企業CD = " & apFcZerKigyoCd & " or M_店舗.FCｻﾞｰ企業CD = " & apFcZerKigyoCd & ")"
	xSql = xSql & " and M_店舗.店舗区分 = 0 "	
	xSql = xSql & " order by 1,4,2 "

	agstrKanriKubunResult = cfMkArraySearchData(xSql, aglngKanriKubunCnt, agstrKanriKubunData, false)
	Select Case agstrKanriKubunResult
		Case SQL_NG
			call csOutputLogTxt(err.number, "afGetKanriKubun(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr042")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			aglngKanriKubunCnt = 0
	End Select

	afGetKanriKubun = True
	Exit Function
End Function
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｻﾞｰ企業を検索
'*  更新履歴　	: 2006/05/29 Rev 6.5.30 新規作成 by 安倍
'*              : 2009/06/11 Ver 9.6.11 企業選択なしのとき、店舗･部署･管理区分を全件表示するよう修正 By 大庭
'************************************************************************
Dim xSql 
DIM xTemp
DIM xTempData()
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
'	xSql = "SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
'	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd & ") FC_店舗"
'	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
'	xSql = xSql & " LEFT JOIN M_企業修正" 
'	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
'	'自企業用ｾﾚｸﾄ
'	xSql = xSql & " union SELECT 0 as 企業CD, '(自企業)' as 企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
''	xSql = xSql & " union SELECT M_企業.企業CD, '(自企業)' as 企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
'	xSql = xSql & " LEFT JOIN M_企業修正" 
'	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
'	xSql = xSql & " where M_企業.企業CD = " & apFcZerKigyoCd
'	xSql = xSql & " GROUP BY "
'	xSql = xSql & " M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
'	'選択なし用ｾﾚｸﾄ
'	xSql = xSql & " union SELECT -99 as 企業CD,'選択なし' ,0,0,0,0 "
'	xSql = xSql & " ORDER BY 企業CD" 

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & apFcZerKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr042")
		call asDisplayMsg(99)
		exit function
	end select

	'決算日を求める
	apstrKessanD = cfZeroFmt(xTempData(0,0),2)	'決算日
	agintGetudoFlg = cint(xTempData(1,0))		'月度ﾌﾗｸﾞ

	apstrDefDay = Format(apstrSysDate,"yyyy/mm/dd")
	'月度指定時のデフォルト値を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'日時範囲指定時の開始日デフォルト値検索
	call csGetGetudoDate(apstrDefMonth,apstrKessanD,agintGetudoFlg,apstrStartDay,apstrEndDay)
	
	'検索データの取得
	'apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)
	
	apstrKigyoResult = cfGetKigyoE(apFcZerKigyoCd, apstrStartDay, 9, aglngKigyoCnt, apstrKigyoData, false)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			call asDisplayMsg(3)
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr042")
			call asDisplayMsg(99)
			exit function
	end select

	
	afGetKigyoM = true	'戻値セット
	Exit Function
end function

function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴	: 2006/05/29 Rev 6.5.30 新規作成 by 安倍
'*          　  : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応、
'*          　  : 　　　　　　　　　　　企業選択なしのとき、店舗･部署･管理区分を全件表示する By 大庭
'************************************************************************
Dim xSql	
	
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
Dim xSysDate
	
	afGetTenpoM = false		'戻り値初期化

'	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
'	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
'	case SQL_NG
'	'エラー
'		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr042")
'		call asDisplayMsg(99)
'		exit function
'	end select
'
'	xSysDate = Format(apstrSysDate,"yyyy/mm/dd")
'
'	call csGetGetudo(xSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
'	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
'
'
'	'SQL文作成
''	xSql = "  SELECT 0, right('00000000' + convert(varchar, 企業CD), 8) + right('0000' + convert(varchar, 店舗CD), 8) as 店舗CD, "
''	xSql = xSql & " 店舗名称 FROM M_店舗 WHERE 企業CD=" & apFcZerKigyoCd & " AND 店舗区分=0 "
''	xSql = xSql & "  UNION SELECT 企業CD, right('00000000' + convert(varchar, 企業CD), 8) + right('0000' + convert(varchar, 店舗CD), 8) as 店舗CD "
'	xSql = "  SELECT 0 ,M_店舗.店舗CD,店舗名称 FROM M_店舗 "
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
'	xSql = xSql & " WHERE M_店舗.企業CD=" & apFcZerKigyoCd & " AND 店舗区分=0 "
'	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"	
'	xSql = xSql & " UNION  "
'	xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD,店舗名称 FROM M_店舗 "
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"	
'	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd & " AND 店舗区分=0 "
'	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"	


'	xSql = " SELECT  case when M_店舗.企業CD=" & apFcZerKigyoCd & " then 0 else M_店舗.企業CD end"
'	xSql = xSql & " ,case when M_店舗.企業CD=" & apFcZerKigyoCd & " then '00000000' "
'	xSql = xSql & "             else right('00000000' + convert(varchar, M_店舗.企業CD), 8) END + right('0000' + convert(varchar, M_店舗.店舗CD), 4) as 店舗CD "
'	xSql = xSql & " ,店舗名称 FROM M_店舗 "
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
'	xSql = xSql & " WHERE (M_店舗.企業CD=" & apFcZerKigyoCd & " or FCｻﾞｰ企業CD=" & apFcZerKigyoCd & ") AND 店舗区分=0 "
'	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
'
'	'企業選択なし用SELECT
'	xSql = xSql & " UNION  "
'	xSql = xSql & " SELECT -99, case when M_店舗.企業CD=" & apFcZerKigyoCd & " then '00000000' "
'	xSql = xSql & "             else right('00000000' + convert(varchar, M_店舗.企業CD), 8) END + right('0000' + convert(varchar, M_店舗.店舗CD), 4) as 店舗CD "
'	xSql = xSql & " ,店舗名称 FROM M_店舗 "
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
'	xSql = xSql & " WHERE (M_店舗.企業CD=" & apFcZerKigyoCd & " or FCｻﾞｰ企業CD=" & apFcZerKigyoCd & ") AND 店舗区分=0 "
'	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	
'	xSql = xSql & " ORDER BY 1,2 "

	'検索データの取得
'	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		

	apstrTenpoResult = cfGetTenpoE(apFcZerKigyoCd, apstrStartDay, 9, aglngTenpoCnt, apstrTenpoData, false)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr042")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
Sub asDisplayMsg(xErr)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gbr040/error.asp?errorCd=<% = xErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

