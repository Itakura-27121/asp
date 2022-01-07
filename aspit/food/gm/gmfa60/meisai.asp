<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2004/02/18 Ver 001 版数を001とする  by toho大森
'*              : 2007/05/11 Rev7.5.11 発注条件指定へのボタン表示/非表示機能の追加対応
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
	Dim aglngShiiresakiCnt		'仕入先データ数
	Dim aglngRecNum				'先頭データナンバー
	Dim aglngShiireCd_top		'現ページ先頭仕入先CD
	Dim aglngShiireCd_bottom	'現ページ最終仕入先CD
	Dim aglngKigyoCd			'企業CD
	Dim aglngUserCd				'ユーザID
	Dim agstrUserID
	Dim agstrGPID
	Dim agstrMenuTitle()
	Dim agstrTitle()
	Dim agintError

	'メイン
	call asMain
	
Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	agstrUserID = Request("hidUserID")
	agstrGPID = Request("hidGPID")
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	<script Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化

	//親メニューのチェックボックスのON・OFFに応じて子メニューを連動ON・OFF
	//Mid：メニューID(親子共通) SelValue：親メニューのチェックボックスのON・OFF
	function CheckSet(Mid,SelValue)		
	{	
		//子メニューの数分ループ
		for(ix=0; ix<=document.frmMenu.elements["check"].length-1; ix++){
			if (document.frmMenu.check[ix].value == Mid){
				document.frmMenu.check[ix].checked = SelValue;
				if (document.frmMenu.check[ix].checked==true){
					document.frmMenu.hidMid[ix].value='';}
				else{
					document.frmMenu.hidMid[ix].value=document.frmMenu.check[ix].value;}
				}
		}
		return true;
	}

	//検索実行後のコマンド画面の変更処理(検索データ有り)
	function CommandRedrawOK()
	{
		//表示件数と更新ボタン使用ON・OFF値(HTMLにてセット)をPOST
		var apintKensu = csGetCookie("DefaultKensu");
		if (apintKensu==""){apintKensu=15;}
		frmCommand.selHyoujiKensuList.value=apintKensu;
		frmCommand.submit();
	}
	//検索実行後のコマンド画面の変更処理(検索データ無し)
	function CommandRedrawNone()
	{
		//表示件数と更新ボタン使用ON・OFF値(HTMLにてセット)をPOST
		var apintKensu = csGetCookie("DefaultKensu");
		if (apintKensu==""){apintKensu=15;}
		frmCommand.selHyoujiKensuList.value=apintKensu;
		frmCommand.submit();
	}
	-->
	</script>
	</head>
	<%
	apstrPhase = Request("hidPhase")					'フェイズ設定
	aglngKigyoCd = Request("hidKigyoCd")				'企業CD
	aglngUserCd = Session("LogonID")					'ユーザID

	call csGetCookie

	select Case apstrPhase
	Case 0
	'メニュー表示
		if Not(afGetMenuTitle()) then
			call asDisplayMsg(agintError)
			exit sub
		end if

		call asArraySet
		call asEditHTML
	Case 1
	'更新
		if Not(asKoushinEndHTML()) then
			call asDisplayMsg(agintError)
			exit sub
		end if
		call asDisplayMsg(agintError)
	End select
End sub
%>

<% 
function afGetMenuTitle()
'************************************************************************
'*  関数名　　: afGetMenuTitle() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ定義ﾃﾞｰﾀの取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp

	afGetMenuTitle = false		'戻値初期化

'	Response.Write Session("WK_ComType")

	'SQL生成：メニュー定義・メニュー管理・未使用PGメニューをJOIN
	' → 未使用PGメニューの企業CDを取得しNULLであれば未使用設定なしと判断
	xSql = "SELECT MT.ｻﾌﾞﾒﾆｭｰID,MT.表示順位,MT.ﾀｲﾄﾙ,MT.LinkURL,MT.ｺﾒﾝﾄ, "
	xSql = xSql & "MT.GPID,MT.ｻﾌﾞｸﾞﾙｰﾌﾟ名称,MT.ﾒﾆｭｰID,MP.企業CD "
	xSql = xSql & ", isnull(MT.上位ﾀｲﾄﾙ, '') as 上位ﾀｲﾄﾙ, isnull(MP.表示ﾌﾗｸﾞ, 0) as 表示ﾌﾗｸﾞ "
	xSql = xSql & "FROM M_ﾒﾆｭｰ定義 MT "
	xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰ管理 MK "
	xSql = xSql & "  ON MT.ﾒﾆｭｰID = MK.ﾒﾆｭｰ番号 "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & "(SELECT * FROM M_未使用PGﾒﾆｭｰ "
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD") 
	xSql = xSql & " AND ﾕｰｻﾞID = '" & agstrUserID & "') MP "
	xSql = xSql & "  ON  MT.GPID = MP.GPID "
	xSql = xSql & "  AND MT.ﾒﾆｭｰID = MP.ﾒﾆｭｰID "
	xSql = xSql & "  AND MT.ｻﾌﾞﾒﾆｭｰID = MP.ｻﾌﾞﾒﾆｭｰID "
	xSql = xSql & "  AND MT.LinkURL = MP.LinkURL "
	xSql = xSql & "WHERE MT.GPID = " & agstrGPID & " "
	xSql = xSql & "AND MK.企業CD = " & Session("wk_ComCD") & " "
	xSql = xSql & "AND MK.ﾕｰｻﾞID = '" & agstrUserID & "' "
	xSql = xSql & "ORDER BY MT.ﾒﾆｭｰID,MT.ｻﾌﾞﾒﾆｭｰID,MT.表示順位 "
	
'	Response.Write xSql
'	Response.end
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	
	select case xResult
	case SQL_NG	'エラー
		Call csOutputLogtxt(Err.Number, "afGetMenuTitle(meisai.asp) : " & Err.Description & " : " & xSql, "Error", "gmfa60")
		agintError = 99
		exit function
	case SQL_DATA_NONE	'検索データ無し
		agintError = 3
		exit function
	end select
	
	afGetMenuTitle = True		'戻値設定
	
end function
%>

<%
sub asArraySet()
'************************************************************************
'*  関数名　　: asArraySet() 
'*  版数　　　: 001
'*  機能概要　: メニュー作成用テーブル作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xIdx			'ｶｳﾝﾀ
Dim xIdx2			'ｶｳﾝﾀ
Dim xMenuIdx		'ｶｳﾝﾀ
Dim apMenuID		'控ﾒﾆｭｰID
Dim apSubMenuID		'控subﾒﾆｭｰID
Dim apID			'控ID

	'変数初期化
	apMenuID=0
	apSubMenuID=0
	xIdx2=0
	
	'メニュー作成用テーブル作成
	for xIdx=0 to ubound(agstrTitle,2)
		redim preserve agstrMenuTitle(10,xIdx2)
		'ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰIDでｷｰﾌﾞﾚｲｸ
		if ccur(apSubMenuID)<>ccur(agstrTitle(0,xIdx)) or ccur(apMenuID)<>ccur(agstrTitle(7,xIdx)) then
			'列が3列以下の場合は列を追加(4列)
			Do until (xIdx2) Mod 4 = 0 or xIdx = 0
				agstrMenuTitle(0,xIdx2)=apID
				xIdx2=xIdx2+1
				redim preserve agstrMenuTitle(10,xIdx2)
			Loop
			'ｻﾌﾞﾒﾆｭｰ単位の表示順初期化
			xMenuIdx=1
		end if
		'表示順のチェック
		Do until ccur(xMenuIdx)=ccur(agstrTitle(1,xIdx))
			'表示順が一致しない場合は空白テーブル追加
			agstrMenuTitle(0,xIdx2)=apID
			xIdx2=xIdx2+1
			xMenuIdx=xMenuIdx+1
			redim preserve agstrMenuTitle(10,xIdx2)
		Loop
		'表示順が一致した場合はテーブルにデータセット
		agstrMenuTitle(0,xIdx2)=right("00" & agstrTitle(7,xIdx),3) & right("0" & agstrTitle(0,xIdx),2)	'位置ID
		agstrMenuTitle(1,xIdx2)=agstrTitle(2,xIdx)		'ﾀｲﾄﾙ
		agstrMenuTitle(2,xIdx2)=agstrTitle(3,xIdx)		'URL
		agstrMenuTitle(3,xIdx2)=agstrTitle(4,xIdx)		'ｺﾒﾝﾄ
		agstrMenuTitle(4,xIdx2)=agstrTitle(6,xIdx)		'ｻﾌﾞﾒﾆｭｰ名称
		agstrMenuTitle(5,xIdx2)=agstrTitle(5,xIdx)		'ASPIT･仕入先･店舗･本部区分
		agstrMenuTitle(6,xIdx2)=agstrTitle(7,xIdx)		'ﾒﾆｭｰID
		agstrMenuTitle(7,xIdx2)=agstrTitle(0,xIdx)		'ｻﾌﾞﾒﾆｭｰID
		agstrMenuTitle(8,xIdx2)=agstrTitle(8,xIdx)		'M_未使用PGﾒﾆｭｰの企業CD(存在すれば未使用ﾒﾆｭｰとなる)
		agstrMenuTitle(9,xIdx2)=agstrTitle(9,xIdx)		'上位ﾀｲﾄﾙ
		agstrMenuTitle(10,xIdx2)=agstrTitle(10,xIdx)	'表示ﾌﾗｸﾞ
		
		apID=agstrMenuTitle(0,xIdx2)
		apSubMenuID = agstrTitle(0,xIdx)
		apMenuID = agstrTitle(7,xIdx)
		xMenuIdx=xMenuIdx+1
		xIdx2=xIdx2+1
	next
	
	'最終行処理
	Do until (xIdx2) Mod 4 = 0 or xIdx = 0
		redim preserve agstrMenuTitle(10,xIdx2)
		agstrMenuTitle(0,xIdx2)=apID
		xIdx2=xIdx2+1
	Loop
	
end sub
%>

<% 
sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML() 
'*  機能概要    : 画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2004/02/18 Ver 001 版数を001とする  by toho大森
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx		'カウンタ
Dim xIdx2		'カウンタ
Dim xMenuIdx	'カウンタ(親メニューID通番)
Dim xSMenuIdx	'カウンタ(子メニューID通番)
Dim xChkIdx		'カウンタ(チェック用)
Dim apMenuID	'控メニューID
Dim apChkID		'控メニューID(チェック用)
Dim apOnFlg		'子メニュー使用フラグ

Dim xUserAgent
Dim xDivWidth
Dim xCheckId
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xDivWidth = "100%"
    Else
        xDivWidth = "calc(100% - 10px)"
    End If
%>
<script language="JavaScript">
<!--//
function afChecked(apMenuIdx, apChecked) {
	var	apIdx;
	var	apIdx2;
	var apMode = false;

	if(apChecked == true) {
		// チェックをOFFからONへ
		frmMenu.hidMid[apMenuIdx].value = '';

		// 自分を上位ﾀｲﾄﾙに持つ下位ﾀｲﾄﾙがあるかチェック
		for(apIdx = 0, apIdx2 = 0 ; apIdx < <%=UBound(agstrMenuTitle, 2)%> ; apIdx++) {
			if(frmMenu.hidTitle[apIdx].value != '') {
				if(frmMenu.hidTitle[apMenuIdx].value == frmMenu.hidJyouiTitle[apIdx2].value) {
					// 関連する下位ﾀｲﾄﾙ発見
					apMode = true;

					if(frmMenu.check[apIdx2].checked == true || frmMenu.hidHyoujiFlg[apIdx2].value == 1) {
						// 下位ﾀｲﾄﾙが未使用でない、または上位ﾀｲﾄﾙに表示有りの場合
						apMode = false;
						break;
					}
				}
				apIdx2++;
			}
		}
	
		if(apMode == true) {
			alert('「' + frmMenu.hidTitle[apMenuIdx].value + '」に関連するメニューの表示設定を行ってください');
		}
	} else {
		// チェックをONからOFFへ
		frmMenu.hidMid[apMenuIdx].value = frmMenu.check[apMenuIdx].value;

		// 自分が上位ﾀｲﾄﾙを持っていて、上位ﾀｲﾄﾙがチェックされているか調べる
		if(frmMenu.hidJyouiTitle[apMenuIdx].value != '') {
			for(apIdx = 0, apIdx2 = 0 ; apIdx < <%=UBound(agstrMenuTitle, 2)%> ; apIdx++) {
				if(frmMenu.hidTitle[apIdx].value != '') {
					if(frmMenu.hidJyouiTitle[apMenuIdx].value == frmMenu.hidTitle[apIdx2].value
					&& frmMenu.hidHyoujiFlg[apIdx2].value == 0) {
						if(confirm('「' + frmMenu.hidTitle2[apMenuIdx].value + '」を「' + frmMenu.hidJyouiTitle[apMenuIdx].value + '」に表示しますか') == true) {
							frmMenu.hidHyoujiFlg[apMenuIdx].value = 1;
						} else {
							frmMenu.hidHyoujiFlg[apMenuIdx].value = 0;
						}
					}

					apIdx2++
				}
			}
		}
	}
	
}
//-->
</script>
<body OnLoad="CommandRedrawOK();" style="margin: 5px 0px;">
	<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1;top: 5px; padding: 0 5px;">
	<table width="30%"BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="15">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="12px" nowrap>
			<font color="white">設定ユーザID</font></td>
		<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px">
			<% = agstrUserID %></td></tr>
	</table></div>
	<div id="Layer_Bottom" style="position:absolute; width:<%=xDivWidth%>; height:90%; overflow: auto;z-index:1; top: 35px; padding: 0 5px;">
<%
	apMenuID=0
	xMenuIdx=0
	xSMenuIdx=0
	For xIdx=0 to ubound(agstrMenuTitle,2)
		if ccur(apMenuID)<>ccur(agstrMenuTitle(0,xIdx)) then
			if xIdx<>0 then
			%></tr><%
			end if
			apMenuID = agstrMenuTitle(0,xIdx)
				Response.Flush 
%>

	<table width="100%" height="8" bordercolor=SaddleBrown border=0 CELLSPACING="0" CELLPADDING="0">
	<form name="frmMenu" action="meisai.asp" method="post" target="fraMeisai">
	<tr bgcolor=SaddleBrown nowrap height=25px>
	    <td width="100%" colspan=3>
			&nbsp;<b><font color=white><%=agstrMenuTitle(4,xIdx)%></font></b></td>
	    <td width="100%" align=right>
			<%xMenuIdx=xMenuIdx+1		'親メニュー通番のインクリメント
			  'サブメニュー名称が未設定の場合はボタン非表示
			  if agstrMenuTitle(4,xIdx) <> "" then%>
				<%'%>
					<input type="button" name="btnSubIdOn<%=xMenuIdx%>" value="全選択"
					 style="HEIGHT: 20px; WIDTH: 46px" onclick="CheckSet('<%=agstrMenuTitle(0,xIdx)%>',true)">
					<input type="button" name="btnSubIdOff<%=xMenuIdx%>" value="全解除"
					 style="HEIGHT: 20px; WIDTH: 46px" onclick="CheckSet('<%=agstrMenuTitle(0,xIdx)%>',false)">
				&nbsp;<a name=<%=agstrMenuTitle(0,xIdx)%>></a>
			<%end if%>
			</td></tr>
	<tr bgcolor="" nowrap>
<%
			xIdx2=1
		end if
		if xIdx2=1 and xIdx <> 0 then
%>	
	</tr>
	<tr nowrap><%
		end if
		if xIdx2=1 then
%>		<%
		end if
%>
		<td width="25%" ><table width="100%"><tr>
			<td width=10px>
<%	'タイトルが未設定の場合はチェックボックス非表示 
	'子メニューのチェックボックスはNAME共通で配列とし、VALUEにメニュー合成コードを設定する。
	'また、ユニークキー項目としてURLもNAME共通配列としPOSTする。→更新時はこの2つの値を利用。 
	xCheckId = "check_" & xIdx & "_" & xIdx2
%>
<%	if agstrMenuTitle(1,xIdx) <> "" then	%>
<%		if isnull(agstrMenuTitle(8,xIdx)) = true then	%>
				<!-- 現在使用中のメニューの表示 -->
				<input type="checkbox" name="check" value="<%=agstrMenuTitle(0,xIdx)%>" id="<%= xCheckId %>"
					onclick="afChecked(<%=xSMenuIdx%>, check[<%=xSMenuIdx%>].checked);" checked>
				<input type="hidden" name="hidMid" value="">
<%		else	%>
				<!-- 未使用となっているメニューの表示 -->
				<input type="checkbox" name="check" value="<%=agstrMenuTitle(0,xIdx)%>" id="<%= xCheckId %>"
					onclick="afChecked(<%=xSMenuIdx%>, check[<%=xSMenuIdx%>].checked);">
				<input type="hidden" name="hidMid" value="<%=agstrMenuTitle(0,xIdx)%>">
<%		end if	%>
				<input type="hidden" name="hidURL" value="<% = agstrMenuTitle(2,xIdx) %>">
				<input type="hidden" name="hidMenuID" value="<%= agstrMenuTitle(6, xIdx)%>">
				<input type="hidden" name="hidSubMenuID" value="<%= agstrMenuTitle(7, xIdx)%>">
				<input type="hidden" name="hidJyouiTitle" value="<%= agstrMenuTitle(9, xIdx)%>">
				<input type="hidden" name="hidHyoujiFlg" value="<%= agstrMenuTitle(10, xIdx)%>">
				<input type="hidden" name="hidMid2" value="<%= agstrMenuTitle(0, xIdx)%>">
				<input type="hidden" name="hidTitle2" value="<%= agstrMenuTitle(1, xIdx)%>">
<%		xSMenuIdx=xSMenuIdx+1		'子メニュー通番のインクリメント	%>
<%	end if	%>
			</td>
			<td>
				<label for="<%= xCheckId %>" style="color:black"><%=agstrMenuTitle(1,xIdx)%></label>
				<input type="hidden" name="hidTitle" value="<%= agstrMenuTitle(1, xIdx)%>">
			</td>
		</tr></table></td>
<%
		xIdx2=xIdx2+1
		if xIdx2>4 then xIdx2=1
	next
%>
	</tr>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidUserID" value="<%=agstrUserID%>">
	<input type="hidden" name="hidGPID" value="<%=agstrGPID%>">
	</form></table></div>
	<%'メニューデータが存在するので更新ボタンを使用可能にする
	  'POSTは上のCommandRedrawOK()にて行う %>
	<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		<input type="hidden" name="selHyoujiKensuList">
		<input type="hidden" name="hidCommandPhase" value="0">
	</form>		
</body>

</html>
<%
end sub
%>

<%
function asKoushinEndHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinEndHTML() 
'*  版数　　　: 002
'*  機能概要　: 更新後のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim i
dim aplngRecCnt		'更新
dim aphidMid
dim aphidURL
dim aphidHyoujiFlg
Dim aphidMid2

	on error resume next

	asKoushinEndHTML = false

	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
'	objConn.BeginTrans

	aphidMid = split(cstr(Request("hidMid")),",",-1,1)
	aphidURL = split(cstr(Request("hidURL")),",",-1,1)
	aphidHyoujiFlg = Split(CStr(Request("hidHyoujiFlg")), ",", -1, 1)
	aphidMid2 = split(cstr(Request("hidMid2")),",",-1,1)
'	Response.Write Request("hidMid") &"<BR>"
'	Response.Write Request("hidURL") &"<BR>"
'	Response.Write aphidMid(0) &"<BR>"
'	Response.Write aphidURL(0) &"<BR>"
'	Response.end
	
	'未使用PGメニューのデータ削除
	xStr = "DELETE FROM M_未使用PGﾒﾆｭｰ "
	xStr = xStr & "WHERE 企業CD = " & Session("wk_ComCD") & " "
	xStr = xStr & "AND ﾕｰｻﾞID = '" & agstrUserID & "' "
'	Response.Write xStr
'	Response.end
	if cfExecSql(xStr) = false then
		Call csOutputLogtxt(Err.Number, "asKoushinEndHTML(meisai.asp) : " & Err.Description & " : " & xStr, "Error", "gmfa60")
		agintError = 99
		call cfCloseDatabase
		exit function
	end if	

	'未使用PGメニューにデータ登録
	For i=0 to ubound(aphidMid)
		if (trim(aphidMid(i)) <> "" and trim(aphidURL(i)) <> "") Or (Trim(aphidMid2(i)) = "" And Trim(aphidURL(i)) <> "" And CLng(aphidHyoujiFlg(i)) = 1) then
				'登録
				xStr = "INSERT INTO M_未使用PGﾒﾆｭｰ "
				xStr = xStr & "(企業CD,ﾕｰｻﾞID,GPID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,表示ﾌﾗｸﾞ,更新ﾕｰｻﾞID,更新日付) "
				xStr = xStr & "VALUES ( "
				xStr = xStr & ""  & Session("wk_ComCD") & ","
				xStr = xStr & "'" & agstrUserID & "',"
				xStr = xStr & ""  & agstrGPID & ","
				If aphidMid(i) = "" Then
					xStr = xStr & ""  & clng(left(trim(aphidMid(i)),3)) & ","
					xStr = xStr & ""  & clng(mid(trim(aphidMid(i)),4)) & ","
				Else
					xStr = xStr & ""  & clng(left(trim(aphidMid2(i)),3)) & ","
					xStr = xStr & ""  & clng(mid(trim(aphidMid2(i)),4)) & ","
				End If
				xStr = xStr & "'" & cstr(trim(aphidURL(i))) & "',"
				xStr = xStr & CLng(aphidHyoujiFlg(i)) & ", "
				xStr = xStr & "'" & aglngUserCd & "',"
				xStr = xStr & "'" & cfSetDatetime & "')"

				if cfExecSql(xStr) = false then
					Call csOutputLogtxt(Err.Number, "asKoushinEndHTML(meisai.asp) : " & Err.Description & " : " & xStr, "Error", "gmfa60")
					agintError = 99
					call cfCloseDatabase
					exit function
				end if	
		end if
	next

	'エラーチェック
	if err<>0 then
		'エラー有り
		agintError = 2
		call cfCloseDatabase
		exit function
	end if

	call cfCloseDatabase
	asKoushinEndHTML = true
	agintError = 1

End function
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
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "更新に失敗しました"
	case 3
		apstrMsg = "検索データがありません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	
	<body onload="CommandRedrawNone();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
		<%'メニューデータが存在しないので更新ボタンを使用不可にする
		  'POSTは上のCommandRedrawNone()にて行う %>
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList">
			<input type="hidden" name="hidCommandPhase" value="1">
		</form>		
	</body>
	</html>
	<% 

End sub
%>
