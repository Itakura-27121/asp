<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/02 Ver 001 ?A???d001?A??E?e  by ????
'*                : 2002/04/02 Ver 002 科目ﾘｽﾄに集計科目を表示しない by Hayashida
'*				　: 2012/08/27 Rev 12.8.27 集計分類登録機能追加　by 酒匂
'*          　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*          　　　: Rev 24.5.16 V2A9-846 大分類削除における食材マスタの内部エラー解消について（s-1260） by メーダーヴィ
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngDaibunruiCd		'大分類コード
	Dim agstrDaibunruiNm		'大分類名称
	Dim aglngKamokuCd			'科目コード
	Dim apstrKamoku()			'配列
	Dim agstrKamokuNm			'科目名称
	Dim aplngRecCnt				'レコードカウント
	Dim aglngSyukeiBunruiCd		'集計分類コード
	Dim apstrSyukeiBunrui()		'配列
	Dim agstrSyukeiBunruiNm		'集計分類名称
	Dim aplngSyukeiBunruiRecCnt	'レコードカウント
	Dim aglngKigyoCd			'企業ＣＤ
	Dim agintPhase				'ﾌｪｰｽﾞ
	Dim agblnResultFlg			'検索結果
	Dim aglngRecCnt				'更新件数

    Const P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST = 7   '見締め発注データが存在する
    Const P_CON_RESULT_CODE_SHOKUZAI_DATA_EXIST = 8   '企業食材/業者企業食材データが存在する
	
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	'ﾌｨｰﾙﾄﾞ設定
	aglngDaibunruiCd = Request("hidDaibunruiCd")	'大分類コード
	agstrDaibunruiNm = Request("hidDaibunruiNm")	'大分類名称
	aglngKamokuCd = Request("selKamoku")			'科目ｃｄ
	agstrKamokuNm = Request("hidKamokuNm")			'科目名称
	aglngSyukeiBunruiCd = Request("selSyukeiBunrui")			'集計分類ｃｄ
	agstrSyukeiBunruiNm = Request("hidSyukeiBunruiNm")			'集計分類名称
	aplngSyukeiBunruiRecCnt = Request("hidSyukeiBunruiCnt")		'集計分類レコードカウント
	
	'フェイズ設定
	agintPhase = Request("hidPhase")
	
		'科目名称リストで使用する配列にデータセット			
'-----2002/04/02 集計科目は表示しない　by Hayashida
	xStr="SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目" & _
	         " Where 企業CD = " & aglngKigyoCd & " AND 集計区分<>1"
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aplngRecCnt,apstrKamoku,True)
	select case agblnResultFlg
	case SQL_DATA_NONE
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select


'Rev 12.8.27 add-str　集計分類マスタの取得
	xStr="SELECT M_集計分類.集計分類CD,M_集計分類.集計分類名称 FROM M_集計分類" & _
	         " Where 企業CD = " & aglngKigyoCd
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aplngSyukeiBunruiRecCnt,apstrSyukeiBunrui,True)
	select case agblnResultFlg
	case SQL_DATA_NONE
		aplngSyukeiBunruiRecCnt = 0
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
'Rev 12.8.27 add-end


	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
        'DB接続
        If cfConnectDatabase Then
            '企業食材/業者企業食材データが存在する
            If Not (afCheckKigyoShokuzaiData() OR afCheckGyoushaKigyoShokuzaiData()) Then
                'DB接続解除
                Call cfCloseDatabase
                Exit Sub
            End If
            call asDelHTML
            'DB接続解除
            Call cfCloseDatabase
        Else
            'DB接続エラー
            Call asDisplayMsg(99)
            Exit Sub
        End If		
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{
	if (document.frmKakunin.selKamoku.value==""){
		alert("科目コードを選択してください");
		return false;
	}
	//大分類名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidDaibunruiNm","大分類名称" %>
	//大分類名称文字数チェック
	<% csChkLength "document.frmKakunin.hidDaibunruiNm","20" %>
	
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	if (document.frmKakunin.selKamoku.value==""){
		alert("科目コードを選択してください");
		return false;
	}

	//大分類CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidDaibunruiCd","大分類CD" %>
	//大分類CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidDaibunruiCd" %>
	//大分類CD数値チェック
	<% csIsCode "document.frmKakunin.hidDaibunruiCd" %>
	//大分類名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidDaibunruiNm","大分類名称" %>
	//大分類CDを全角から半角へ変換
	<% csChkLength "document.frmKakunin.hidDaibunruiNm","20" %>
	return true;
}

//更新時処理
function afjKoushin(){ 
	frmKakunin.hidPhase.value=9;
	if (afChkKakunin()){
		frmKakunin.hidPhase.value=9;
		frmKakunin.hidKamokuNm.value=frmKakunin.selKamoku[frmKakunin.selKamoku.selectedIndex].text;
		if (frmKakunin.hidSyukeiBunruiCnt.value != 0){ 
			frmKakunin.hidSyukeiBunruiNm.value=frmKakunin.selSyukeiBunrui[frmKakunin.selSyukeiBunrui.selectedIndex].text;
		}
		frmKakunin.submit();
	}
	return true;
}


//新規登録時処理
function afjShinki(){
	frmKakunin.hidPhase.value=9;
	if (afChkShinki()){
		frmKakunin.hidPhase.value=8;
		frmKakunin.hidKamokuNm.value=frmKakunin.selKamoku[frmKakunin.selKamoku.selectedIndex].text;
		if (frmKakunin.hidSyukeiBunruiCnt.value != 0){ 
			frmKakunin.hidSyukeiBunruiNm.value=frmKakunin.selSyukeiBunrui[frmKakunin.selSyukeiBunrui.selectedIndex].text;
		}
		frmKakunin.submit();
	}

}
	
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'*			　: 2012/08/27 Rev 12.8.27 集計分類登録機能追加　by 酒匂
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr =" SELECT M_大分類.大分類CD" & _
		  ",M_大分類.大分類名称" & _
		  ",M_大分類.科目CD" & _
		  ",M_科目.科目名称" & _
		  ",isNull(M_集計分類.集計分類CD,0) as 集計分類CD" & _
		  ",isNull(M_集計分類.集計分類名称,'未設定') as 集計分類名称" & _
		  " FROM M_大分類 LEFT JOIN M_科目 ON" & _
		  " (M_大分類.科目CD = M_科目.科目CD) AND" & _
		  " (M_大分類.企業CD = M_科目.企業CD)" & _
		  " LEFT JOIN M_集計分類関連" & _
		  "   ON  M_大分類.企業CD = M_集計分類関連.企業CD" & _
		  "   AND M_大分類.大分類CD = M_集計分類関連.大分類CD" & _
		  " LEFT JOIN M_集計分類" & _
		  "   ON  M_集計分類関連.企業CD = M_集計分類.企業CD" & _
		  "   AND M_集計分類関連.集計分類CD = M_集計分類.集計分類CD" & _
		  " where M_大分類.企業CD = " & aglngKigyoCd & " and" & _
		  " M_大分類.大分類CD = " & aglngDaibunruiCd
		  
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		agstrDaibunruiNm = objRS("大分類名称")	'大分類名称
		aglngKamokuCd = objRS("科目CD")			'科目CD
		agstrKamokuNm = objRS("科目名称")
		aglngSyukeiBunruiCd = objRS("集計分類CD")
		agstrSyukeiBunruiNm = objRS("集計分類名称")
		call asMeisaiHTML
	end if
	
	call cfCloseDatabase
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'************************************************************************

Dim apstrEnable
	
	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
%>
	<body OnLoad="frmKakunin.hidDaibunruiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="325px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngDaibunruiCd %>
						<input type="hidden" name="hidDaibunruiCd" value="<% = aglngDaibunruiCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
					<td noWrap width="225px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidDaibunruiNm" value="<% = agstrDaibunruiNm %>" style="HEIGHT: 22px; WIDTH:160px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>   
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select id="KamokuList" name="selKamoku" size="1" align="left" value="<%= aglngKamokuCd %>" style="WIDTH:160px">
<%
						call csMakeList(apstrKamoku,0,1,aglngKamokuCd,false,aplngRecCnt)
%>
						</select>
						<input type="hidden" name="hidKamokuNm" value="<%= agstrKamokuNm %>"></td></tr>

<% If aplngSyukeiBunruiRecCnt > 0 Then  ' 集計分類マスタが登録されている場合のみ項目表示%>
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">集計分類名称</font></td>	
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select id="SyukeiBunruiList" name="selSyukeiBunrui" size="1" align="left" value="<%= aglngSyukeiBunruiCd %>" style="WIDTH:160px">
							<OPTION VALUE=0>未設定</OPTION>
<%
						call csMakeList(apstrSyukeiBunrui,0,1,aglngSyukeiBunruiCd,false,aplngSyukeiBunruiRecCnt)
%>
						</select>
						<input type="hidden" name="hidSyukeiBunruiNm" value="<%= agstrSyukeiBunruiNm %>"></td></tr>
<% End If %> 				
 				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="afjKoushin()" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
				</table>
			<input type="hidden" name="hidSyukeiBunruiCnt" value="<%= aplngSyukeiBunruiRecCnt %>">
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidDaibunruiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="325px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidDaibunruiCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right" value="<% = aglngDaibunruiCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
					<td noWrap width="225px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidDaibunruiNm" value="<% = agstrDaibunruiNm %>" style="HEIGHT: 22px; WIDTH: 160px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
					<td valign="center" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select id="KamokuList" name="selKamoku" size="1" align="left" style="WIDTH: 160px">
<%
						call csMakeList(apstrKamoku,0,1,aglngKamokuCd,false,aplngRecCnt)
%>
						</select>
						<input type="hidden" name="hidKamokuNm" value="<%= agstrKamokuNm %>"></td></tr>

<% If aplngSyukeiBunruiRecCnt > 0 Then  ' 集計分類マスタが登録されている場合のみ項目表示%>
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">集計分類名称</font></td>	
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select id="SyukeiBunruiList" name="selSyukeiBunrui" size="1" align="left" value="<%= aglngSyukeiBunruiCd %>" style="WIDTH:160px">
							<OPTION VALUE=0>未設定</OPTION>
<%
						call csMakeList(apstrSyukeiBunrui,0,1,aglngSyukeiBunruiCd,false,aplngSyukeiBunruiRecCnt)
%>
						</select>
						<input type="hidden" name="hidSyukeiBunruiNm" value="<%= agstrSyukeiBunruiNm %>"></td></tr>
<% End If %> 	
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="afjShinki()" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
				</table>
			<input type="hidden" name="hidSyukeiBunruiCnt" value="<%= aplngSyukeiBunruiRecCnt %>">				
			</form></td></tr>
		</table>
	</body>
	</html>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*			　: 2012/08/27 Rev 12.8.27 集計分類登録機能追加　by 酒匂
'************************************************************************
dim xTemp

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="select 大分類CD,大分類名称,科目CD,更新日付,ﾕｰｻﾞID from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaibunruiCd
	objRS.Open xStr,objConn,3,3

	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
'************* 変更 -S- Hayashida **************

		'objRS("大分類名称") = agstrDaibunruiNm
		'objRS("科目CD") = aglngKamokuCd
		'objRS("更新日付") = cfSetdatetime()
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS.Update 
	
		on Error Resume next

			
		'トランザクション開始
		objConn.BeginTrans

		'データ更新
		xStr ="UPDATE M_大分類 SET" & _ 
		      " 大分類名称='" & agstrDaibunruiNm & "'" & _
		      ",科目CD=" & aglngKamokuCd & _
 		      ",更新日付='" & cfSetdatetime() & "'" & _
 		      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 			  " WHERE 企業CD=" & aglngKigyoCd & _
 			  " AND 大分類CD=" & aglngDaibunruiCd

		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'call asDisplayMsg(4)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			exit sub 
		End If

'************* 変更 -E- Hayashida **************


		'M_集計分類関連　DELETE
		xStr ="DELETE FROM M_集計分類関連"
		xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
		xStr = xStr & "   AND 大分類CD=" & aglngDaibunruiCd
		
		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			exit sub 
		End If
		
		'M_集計分類関連　INSERT
		
		If aplngSyukeiBunruiRecCnt > 0 And aglngSyukeiBunruiCd > 0 Then
			'M_集計分類が登録されている　かつ 「未設定」以外を選択時
			
			xStr ="INSERT INTO M_集計分類関連 ("
			xStr = xStr & " 企業CD,大分類CD,集計分類CD,更新日付,ﾕｰｻﾞID"
			xStr = xStr & " ) VALUES ("
			xStr = xStr & aglngKigyoCd & "," & aglngDaibunruiCd & "," & aglngSyukeiBunruiCd  & ","
			xStr = xStr & "'" & cfSetdatetime() & "','" & Session("LogonID") & "')"
		
			objConn.execute xStr,aglngRecCnt

			If ERR.NUMBER = 0 Then
				Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(94)
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				exit sub 
			End If		
			
		End If

		'コミット
		objConn.CommitTrans
		call asDisplayMsg(4)
		
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Function afCheckMishimeHacchuData()
'************************************************************************
'*  関数名      : Function afCheckMishimeHacchuData
'*  機能概要    : 未締め発注データチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp

    afCheckMishimeHacchuData = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 H_発注F.企業CD "
    xSql = xSql & " FROM H_発注F "
    xSql = xSql & " LEFT JOIN M_企業食材 "
    xSql = xSql & " ON H_発注F.企業CD = M_企業食材.企業CD "
    xSql = xSql & " AND H_発注F.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & " WHERE H_発注F.企業CD = " & aglngKigyoCd
    xSql = xSql & " AND H_発注F.発注締ﾌﾗｸﾞ = 0 "
    xSql = xSql & " AND H_発注F.発注数量 > 0 "
    xSql = xSql & " AND M_企業食材.大分類CD = " & aglngDaibunruiCd

    xResultCode = cfGetSearchData(xSql,xTemp,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        Call asDisplayMsg(P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST)
    Case SQL_DATA_NONE
        afCheckMishimeHacchuData = True
    Case Else
        'SQL_NG
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Function afCheckKigyoShokuzaiData()
'************************************************************************
'*  関数名      : Function afCheckKigyoShokuzaiData
'*  機能概要    :「M_企業食材」使用されているかチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.16 V2A9-846 大分類削除における食材マスタの内部エラー解消について（s-1260） by メーダーヴィ
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp

    afCheckKigyoShokuzaiData = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 M_大分類.大分類CD "
    xSql = xSql & " FROM M_大分類 WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_企業食材 WITH(NOLOCK) "
    xSql = xSql & " ON M_大分類.企業CD　=　M_企業食材.企業CD"
    xSql = xSql & " AND M_大分類.大分類CD　=　M_企業食材.大分類CD "
    xSql = xSql & " WHERE M_大分類.企業CD = " & aglngKigyoCd
    xSql = xSql & " AND M_大分類.大分類CD = " & aglngDaibunruiCd

    xResultCode = cfGetSearchData(xSql,xTemp,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        Call asDisplayMsg(P_CON_RESULT_CODE_SHOKUZAI_DATA_EXIST)
    Case SQL_DATA_NONE
        afCheckKigyoShokuzaiData = True
    Case Else
        'SQL_NG
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Function afCheckGyoushaKigyoShokuzaiData()
'************************************************************************
'*  関数名      : Function afCheckGyoushaKigyoShokuzaiData
'*  機能概要    :「M_業者企業食材」使用されているかチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.16 V2A9-846 大分類削除における食材マスタの内部エラー解消について（s-1260） by メーダーヴィ
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp

    afCheckGyoushaKigyoShokuzaiData = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 M_大分類.大分類CD "
    xSql = xSql & " FROM M_大分類 WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & " ON M_大分類.企業CD　=　M_業者企業食材.企業CD"
    xSql = xSql & " AND M_大分類.大分類CD　=　M_業者企業食材.大分類CD "
    xSql = xSql & " WHERE M_大分類.企業CD = " & aglngKigyoCd
    xSql = xSql & " AND M_大分類.大分類CD = " & aglngDaibunruiCd

    xResultCode = cfGetSearchData(xSql,xTemp,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        Call asDisplayMsg(P_CON_RESULT_CODE_SHOKUZAI_DATA_EXIST)
    Case SQL_DATA_NONE
        afCheckGyoushaKigyoShokuzaiData = True
    Case Else
        'SQL_NG
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 002
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*			　: 2012/08/27 Rev 12.8.27 集計分類登録機能追加　by 酒匂
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************

	on Error Resume next

	'トランザクション開始
	objConn.BeginTrans

	xStr ="DELETE from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaibunruiCd
	
	objConn.execute xStr,aglngRecCnt

'************* 変更 -S- Hayashida **************

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans		
		exit sub 
	End If

'************* 変更 -E- Hayashida **************


	'M_集計分類関連　DELETE
	xStr ="DELETE FROM M_集計分類関連"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND 大分類CD=" & aglngDaibunruiCd
		
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		exit sub 
	End If
	
	'コミット
	objConn.CommitTrans
	call asDisplayMsg(3)

End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*			　: 2012/08/27 Rev 12.8.27 集計分類登録機能追加　by 酒匂
'************************************************************************
dim xTemp

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 大分類CD from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaibunruiCd
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
'************* 変更 -S- Hayashida **************

'	xStr ="select 企業CD,大分類CD,大分類名称,科目CD,更新日付,ﾕｰｻﾞID from M_大分類"
'	objRS.Open xStr,objConn,3,3
	
'	objRS.AddNew 
'	objRS("企業CD") = aglngKigyoCd
'	objRS("大分類CD") = aglngDaibunruiCd
'	objRS("大分類名称") = agstrDaibunruiNm
'	objRS("科目CD") = aglngKamokuCd
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update

	on Error Resume next

	'トランザクション開始
	objConn.BeginTrans

	'データ登録
	xStr ="INSERT INTO M_大分類 (" & _
	      " 企業CD" & _
	      ",大分類CD" & _
	      ",大分類名称" & _
	      ",科目CD" & _
	      ",更新日付" & _
	      ",ﾕｰｻﾞID" & _
		   ") VALUES (" & _
		   "" & aglngKigyoCd & _
		   "," & aglngDaibunruiCd & _
		   ",'" & agstrDaibunruiNm & "'" & _
		   "," & aglngKamokuCd & _
		   ",'" & cfSetdatetime() & "'" & _
		   ",'" & Session("LogonID") & "')"
	
		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
			exit sub
		End If

'************* 変更 -E- Hayashida **************

	'M_集計分類関連　DELETE
	xStr ="DELETE FROM M_集計分類関連"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND 大分類CD=" & aglngDaibunruiCd
		
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(92)
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		exit sub 
	End If
		
	'M_集計分類関連　INSERT	
	If aplngSyukeiBunruiRecCnt > 0 And aglngSyukeiBunruiCd > 0 Then
		'M_集計分類が登録されている　かつ 「未設定」以外を選択時
			
		xStr ="INSERT INTO M_集計分類関連 ("
		xStr = xStr & " 企業CD,大分類CD,集計分類CD,更新日付,ﾕｰｻﾞID"
		xStr = xStr & " ) VALUES ("
		xStr = xStr & aglngKigyoCd & "," & aglngDaibunruiCd & "," & aglngSyukeiBunruiCd  & ","
		xStr = xStr & "'" & cfSetdatetime() & "','" & Session("LogonID") & "')"
		
		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			exit sub 
		End If		
			
	End If

	'コミット
	objConn.CommitTrans
	call asDisplayMsg(2)


	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "大分類コード「" & aglngDaibunruiCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "科目マスタが登録されていません"
	case 6
		apstrMsg = "大分類コード「" & aglngDaibunruiCd & "」は登録済みです"
	case P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST
		apstrMsg = "該当の大分類を設定した未締の発注データが存在します。<br>発注を取り消すか、締め時間が過ぎてから改めて削除してください。"
    case P_CON_RESULT_CODE_SHOKUZAI_DATA_EXIST
		apstrMsg = "企業食材マスタまたは業者企業食材マスタで使用されているため、削除できません。"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
	<% if apintMsgCd = 6 then %>
				<form action="meisai.asp" method="post" target="fraMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidDaibunruiCd" value="<% = aglngDaibunruiCd %>">
					<input type="hidden" name="hidDaibunruiNm" value="<% = agstrDaibunruiNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>





