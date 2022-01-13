<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名	: search.asp
'*  機能概要	: 検索条件を表示
'*  備考		:
'*  更新履歴	: 2009/02/26 Ver 001 版数を001とする(Rev 9.2.26)  by 土井
'*  　　　　	: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<title>オーダーブック登録状況ダウンロード</title>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var subWinDL;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChkDL()
{
	if (subWinDL==null){
		return true;
	}
	if (subWinDL.closed){
		return true;
	}else{
		subWinDL.close();
	}
}	
//チェックボックスクリック
function asChkClick()
{
	if (document.frmTJDownload.chkAll.checked==true) {
		document.frmSyuturyoku.chkAll.value = 'on'
	} else {
		document.frmSyuturyoku.chkAll.value = ''
	}
}

//表示条件ラジオボタンクリック
function asRadioClick(intValue)
{
	if (document.frmTJDownload.rdoOrder.value=='1') {		//業態
	    document.frmTJDownload.selTenpoList.setAttribute("disabled", true)
		
	} else {												//店舗
	    document.frmTJDownload.selTenpoList.removeAttribute("disabled")
		//発注分類を変更
		csChgThirdListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,frmTJDownload.selTenpoList.selectedIndex,null,false,true,true,valHacchuGT,txtHacchuGT,cntHacchuGT,1);		
	}
}

//登録状況DLチェック
function afDLChk()
{	
	//必須チェック
	if (document.frmTJDownload.rdoOrder.value=='0' && document.frmTJDownload.selGyotaiList.value=='0') {
		alert("業態を選択してください");
		return false;
	}
	//値セット
	if (document.frmTJDownload.selBunruiList.value=='NOSELECT') {		//列数カウント処理必要
		document.frmSyuturyoku.hidPhase.value = '10'
	} else {															//発注分類選択有りのときは処理しない
		document.frmSyuturyoku.hidPhase.value = '1'	
	}
	document.frmSyuturyoku.rdoOrder.value = document.frmTJDownload.rdoOrder.value			//表示条件
	document.frmSyuturyoku.selGyotaiList.value = document.frmTJDownload.selGyotaiList.value	//業態
	document.frmSyuturyoku.selTenpoList.value = document.frmTJDownload.selTenpoList.value	//店舗
	document.frmSyuturyoku.selBunruiList.value = document.frmTJDownload.selBunruiList.value	//発注分類	
	return true;
}

//EXE終了後の処理
function csExecute(xFlg,xOrder)
{
	switch (xFlg)
	{
		case 100:
			document.frmSyuturyoku.hidPhase.value="3";
			document.frmSyuturyoku.rdoOrder.value=xOrder;
			break;
		case 998:	//データなし
			document.frmSyuturyoku.hidPhase.value="999";
			document.frmSyuturyoku.hidErrCd.value="11";
			break;
		case 999:	//データベースエラー
			document.frmSyuturyoku.hidPhase.value="999";
			document.frmSyuturyoku.hidErrCd.value="99";
	}
		document.frmSyuturyoku.submit();
}

//-->
</script>

</head>

<%
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID

Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agblnResultFlg						'検索結果フラグ
Dim agintComType						'利用者区分
Dim agintTenpoKbn						'店舗区分

Dim agstrGyotaiTbl()					'業態保存配列
Dim agintGyotaiCnt						'業態保存配列・件数
Dim agblnGResultFlg						'業態検索結果フラグ

Dim agstrTenpoTbl()						'店舗保存配列
Dim agintTenpoCnt						'店舗保存配列・件数
Dim agblnTResultFlg						'店舗検索結果フラグ

Dim agstrGHBunruiTbl()					'業態発注分類保存配列
Dim agintGHBunruiCnt					'業態発注分類保存配列・件数
Dim agblnGHBResultFlg					'業態発注分類検索結果フラグ

Dim agstrGTHBunruiTbl()					'業態店舗発注分類保存配列
Dim agintGTHBunruiCnt					'業態店舗発注分類保存配列・件数
Dim agblnGTHBResultFlg					'業態店舗発注分類検索結果フラグ

Dim agintPhase
Dim agstrSessionID
Dim agstrDateTime
Dim agstrCommand
Dim apstrKitenbi
Dim agstrFileName

	call asMain()

    'データベース接続解除
	call cfCloseDatabase

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 002
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	agintComType = cstr(Session("wk_ComType"))	'利用者区分
	agintPhase = cint(Request("hidPhase"))		'処理ﾌﾗｸﾞ
	if agintPhase=0 then
		agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
		agstrDateTime  = cfSetDatetime			'現在日時
	else
		agstrSessionID=request("hidSessionID")
		agstrDateTime=request("hidDateTime")
	end if
	
	'データベース接続
	if Not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "asMain(download.asp):データベース接続エラー " &  err.Description, "Error","gmf740")
		asDisplayMsg(999)
		exit sub
	end if

%>
<body>
<form action="download.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidStrExe">
	<input type="hidden" name="hidintCnt" value="10">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="hidErrCd">
	<input type="hidden" name="rdoOrder" value="<%=Request("rdoOrder")%>">
	<input type="hidden" name="selGyotaiList" value="<%=Request("selGyotaiList")%>">
	<input type="hidden" name="selTenpoList" value="<%=Request("selTenpoList")%>">
	<input type="hidden" name="selBunruiList" value="<%=Request("selBunruiList")%>">
	<input type="hidden" name="chkAll" value="<%=Request("chkAll")%>">
</form>
</body>

<%
	select case agintPhase
	case 0						'**初期表示
		'各マスタデータ取得
		if not (afGetData()) then exit sub
		'JAVA文作成
		'call asEditJAVA
		'HTML作成
		call asMakeHTML
		
	case 1						'**ﾜｰｸ作成処理
		'EXE起動しワーク作成
		call asMkWorkTbl

	case 2						'**ダウンロード処理
		'ﾀﾞｳﾝﾛｰﾄﾞｽﾃｰﾀｽ表示
		call asStatusHTML

	case 3						'**Cab存在チェック
		'ﾌｧｲﾙ存在ﾁｪｯｸ
		agstrFileName = "orderbookentry"
		if Request("selTenpoList")<>"NOSELECT" then
			agstrFileName = "T" & Right(("0000" & Request("selTenpoList")),4) & agstrFileName
		end if
		if Request("selGyotaiList")<>"NOSELECT" then
			agstrFileName = "G" & Right(("0000" & Request("selGyotaiList")),4) & agstrFileName
		end if
		
		if not afExtFile() then
			call asDisplayMsg(12)
			exit sub
		else
			call asBreakHTML
		end if

	case 4						'**Cab出力処理
		'ﾌｧｲﾙ存在ﾁｪｯｸ
		agstrFileName = "orderbookentry"
		if Request("selTenpoList")<>"NOSELECT" then
			agstrFileName = "T" & Right(("0000" & Request("selTenpoList")),4) & agstrFileName
		end if
		if Request("selGyotaiList")<>"NOSELECT" then
			agstrFileName = "G" & Right(("0000" & Request("selGyotaiList")),4) & agstrFileName
		end if
		'Cab出力
		call afCSVDL

	case 10						'**出力列数カウント処理
		'列数ﾁｪｯｸ
		if not afRowCnt() then
			exit sub
		else
			call asBreakHTML2
		end if
		
	case 999					'**エラー処理			
		'ｴﾗｰﾒｯｾｰｼﾞ表示
		asDisplayMsg(request("hidErrCd"))
			
	end select
End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 各マスタデータ取得し配列にセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xTo
Dim xToday
Dim xGatsudo
Dim xTemp
Dim xTempData()
Dim xSql
	
	afGetData=false

	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		exit function
	end select
	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)

	'店舗マスタより店舗区分取得
	if Not (afGetTenpoKbn()) then
		exit function
	end if
	
	'*業態データ取得
	if Not (afGetGyotai()) then
		exit function
	end if

	'*店舗データ取得
	if Not (afGetTenpo()) then
		exit function
	end if

	'*検索条件の発注分類取得
	if agintTenpoKbn = "1" then
		if Not (afGetHacchuBunruiHonbuG()) then exit function
		if Not (afGetHacchuBunruiHonbuGT()) then exit function
	else
		if Not (afGetHacchuBunruiTenpo()) then exit function
	end if
	
	if agintTenpoKbn = "1" then
		'表示区分=業態　業態発注分類
		cgstrSecondValueNm	= "valHacchuG"									'発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtHacchuG"									'発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntHacchuG"									'発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiTbl,cgintFirst)							'配列セット(業態)
		call csMoveArray(agstrGHBunruiTbl,cgintSecond)						'配列セット(発注分類)
		call csMakeSecondArray(agblnGHBResultFlg,agintGyotaiCnt,0,0,1,2)	'Java配列セット
		call csResetSel
		call csChgSecondListValue()

		'店舗リスト
		cgstrSecondValueNm	= "valTenpo"									'店舗ﾘｽﾄﾎﾞｯｸｽALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtTenpo"									'店舗ﾘｽﾄﾎﾞｯｸｽTEXT  JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"									'店舗ﾘｽﾄ業態毎ｶｳﾝﾄJAVA格納配列名
		call csMoveArray(agstrGyotaiTbl,cgintFirst)							'配列セット(業態)
		call csMoveArray(agstrTenpoTbl,cgintSecond)							'配列セット(店舗)
		call csMakeSecondArray(agblnTResultFlg,agintGyotaiCnt,0,0,1,2)		'Java配列セット
		'表示条件=店舗　業態店舗発注分類
		cgstrThirdValueNm = "valHacchuGT"										'業態店舗発注分類ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtHacchuGT"										'業態店舗発注分類ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
		cgstrThirdCountNm = "cntHacchuGT"										'業態店舗発注分類ﾘｽﾄ組織上位毎ｶｳﾝﾄ JAVA格納配列名
		call csMoveArray(agstrGTHBunruiTbl,cgintThird)							'配列セット(業態店舗発注分類)
		'call csResetSel
		call csMakeThirdArray(agblnGTHBResultFlg,agintGyotaiCnt,0,0,1,0,1,2,3)	'Java配列セット
		call csChgSecondListValue
		call csChgThirdListValue 
	end if

	afGetData=true

End Function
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
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim i
%>

<body onload="asWindowChkDL();if (<%=agintTenpoKbn%>=='1') {csChgSecondListValue(frmTJDownload.selTenpoList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
			csChgSecondListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valHacchuG,txtHacchuG,cntHacchuG);}" 
			onUnload="asWindowChkDL();">
<font color="brown"><strong style="font-size:130%">&nbsp;&nbsp;|| オーダーブック登録状況ダウンロード</strong></font>
<table  height="100%" width="100%">
	<tr><td>
	<form action="" method="POST" name="frmTJDownload" target="" onsubmit="return false">
	<!--検索条件-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	  <!--表示条件-->
		<% if agintComType = CON_HONBU then '本部 %>
		<tr>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示条件</font></td>
		<td NOWRAP WIDTH="350px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<input type="radio" value="1" name="rdoJyoken" onclick="rdoOrder.value=this.value;asRadioClick(1);csChgSecondListValue(frmTJDownload.selTenpoList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);csChgSecondListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valHacchuG,txtHacchuG,cntHacchuG);" checked>業態
			&nbsp;&nbsp;
			<input type="radio" value="0" name="rdoJyoken" onclick="rdoOrder.value=this.value;asRadioClick(0);csChgSecondListValue(frmTJDownload.selTenpoList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);csChgSecondListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valHacchuG,txtHacchuG,cntHacchuG);">店舗
			<input type="hidden" name="rdoOrder" value="1">
		</td>
		</tr>
		<% end if %>
	
	  <!--業態名-->
		<% if agintTenpoKbn = "1" then %>
		<tr>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">業態</font></td>
		<td NOWRAP WIDTH="350px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selGyotaiList" style="width:300px" 
				onchange="csChgSecondListValue(frmTJDownload.selTenpoList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
						if (rdoOrder.value=='1' || selTenpoList.value=='NOSELECT') {csChgSecondListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,null,false,true,valHacchuG,txtHacchuG,cntHacchuG);} 
						else {csChgThirdListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,frmTJDownload.selTenpoList.selectedIndex,null,false,true,true,valHacchuGT,txtHacchuGT,cntHacchuGT,1);}">
			<% call csMakeList(agstrGyotaiTbl,0,1,null,false,agintGyotaiCnt) %>
			</select>
		</td></tr>
		<% else %>
			<input type="hidden" name="selGyotaiList" value="<%=agstrGyotaiTbl(0,0)%>" >
			<input type="hidden" name="rdoOrder" value="0" >
		<% end if %>

	  <!--店舗名-->
		<% if agintTenpoKbn = "1" then %>
		<tr height=24>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white" id="idTenpoNm">店舗</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selTenpoList" style="WIDTH:300px" 
				onchange="csChgThirdListValue(frmTJDownload.selBunruiList,frmTJDownload.selGyotaiList.selectedIndex,frmTJDownload.selTenpoList.selectedIndex,null,false,true,true,valHacchuGT,txtHacchuGT,cntHacchuGT,1);" disabled>
			</select></td>
		</td></tr>
		<% else %>
			<input type="hidden" name="selTenpoList" value="<%=agstrTenpoTbl(1,0)%>" >
		<% end if %> 

	  <!--発注分類-->
		<tr>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">発注分類</font></td>
		<td NOWRAP WIDTH="350px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selBunruiList" style="WIDTH: 300px" size=1>
			<% if (agintTenpoKbn <> "1") then '店舗
				  call csMakeList(agstrGTHBunruiTbl,0,1,null,true,agintGTHBunruiCnt)
			   end if %>
			</select>
		</td></tr>

	  <!--表示データ-->
		<tr>
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示データ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="checkbox" name="chkAll" onclick="asChkClick()">未設定食材を含む
		</td></tr>
	</table>
	<br>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		<td nowrap align="center">
			<input type="button" value="ダウンロード" style="HEIGHT: 25px; WIDTH: 110px" id="button1" name="btnTouroku"  
					onclick="if (afDLChk()){frmSyuturyoku.submit();}">
		</td>
		<td nowrap align="center">
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="HEIGHT:25px; WIDTH:110px">
		</td>
	</table>
	</form>
	</td></tr>
</table>
</body>
</html>
<%
End Sub
%>

<%
sub asMkWorkTbl
'************************************************************************
'*  関数名　　: sub asMkWorkTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: VB(gmp740.exe)にて処理実行
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************

Dim xIdx
Dim xEXE
	
	'gmp740.exe に渡すパラメータ作成
	agstrCommand = cstr(aglngKigyoCd)								'自企業
	agstrCommand = agstrCommand & "," & agstrSessionID				'ｾｯｼｮﾝID
	agstrCommand = agstrCommand & "," & agstrDateTime				'作成日時
	agstrCommand = agstrCommand & "," & Request("rdoOrder")			'表示条件(業態:1　店舗:0)
	agstrCommand = agstrCommand & "," & Request("selGyotaiList")	'業態選択値
	agstrCommand = agstrCommand & "," & Request("selTenpoList")		'店舗選択値
	agstrCommand = agstrCommand & "," & Request("selBunruiList")	'発注分類選択値
	agstrCommand = agstrCommand & "," & Request("chkAll")			'表示データ(未設定食材含む:on　含まない:Null)
	agstrCommand = agstrCommand & "," & agstrUserId					'ﾛｸﾞｲﾝﾕｰｻﾞID
	agstrCommand = agstrCommand & "," & ASPIT_TYPE
	
	'gmp740.exe 起動
	xEXE="gmp740.exe " & agstrCommand
%>
<script language="JavaScript">
<!--
	document.frmSyuturyoku.rdoOrder.value = <%=Request("rdoOrder")%>
	document.frmSyuturyoku.hidPhase.value = '2'
	document.frmSyuturyoku.hidStrExe.value = '<%=xEXE%>'
	frmSyuturyoku.submit()
 -->
</script>
<%
end sub
%>

<%
Sub asStatusHTML()
'************************************************************************
'*  関数名      : asStatusHTML()
'*  版数        : 001
'*  機能概要    : ステータス表示HTML文作成
'*  引数        : 
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim apintTemp
Dim apstrTemp()
Dim intPercent      '処理進行率(%)
Dim int_count       'リフレッシュ間隔(秒)
Dim str_exe         '実行EXE情報
Dim str_style       'スタイルシート
Dim str_msg         'メッセージ
Dim wshShell		'オブジェクト
Dim int_order		'表示条件
	
	'引数セット
	int_count = request("hidintCnt")
	str_exe = request("hidStrExe")
	str_msg = request("str_msg")
	int_order = request("rdoOrder")
	If CStr(request.QueryString("str_exeflg"))<>"1" Then
		'exeの実行
		Set wshShell = Server.CreateObject("WScript.Shell")
		wshShell.Run SERVER_EXEPATH & str_exe
		Set wshShell=Nothing
	End If

	'SQL文	
	xSql = "SELECT 処理率 FROM W_処理状況 "
	xSql = xSql & " WHERE SESSIONID = '"  & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrDateTime & "'"

	select case cfMkArraySearchData(xSql,apintTemp,apstrTemp,false)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asStatusHTML(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		Call asDisplayMsg(99)
		Exit Sub
	case SQL_DATA_NONE,SQL_DATA_DEL
		intPercent=0
	case SQL_SUCCESS
		'処理進行率(%)
		intPercent = apstrTemp(0,0) 
	end select

%>
<body>
<% if CInt(intPercent) < 100 then
		if str_msg = "" then
			str_msg = "ダウンロードデータ作成中です。　cabファイル出力までしばらくお待ちください。"
		end if
%>
	<META HTTP-EQUIV="Refresh" 
	CONTENT="<%=Request("hidintCnt")%>;URL=download.asp?rdoOrder=<%=int_order%>&hidPhase=2&hidSessionID=<%=agstrSessionID%>&hidDateTime=<%=agstrDateTime%>&hidintCnt=<%=int_count%>&hidStrExe=<%=str_exe%>&str_style=<%=str_style%>&str_msg=<%=str_msg%>&str_exeflg=1&selGyotaiList=<%=Request("selGyotaiList")%>&selTenpoList=<%=Request("selTenpoList")%>">
	<table width="100%" height="100%" border=0 CELLSPACING="0" CELLPADDING="0">
	<tr height="100%" valign="middle"><td width="100%" align="center">
		<marquee>
			<font color="red"><b><%=str_msg%></b></font>
		</marquee>
		<table style="border: 1px solid black;" CELLSPACING="0" CELLPADDING="0"><tr><td>
		<table width="350px" height="30px" CELLSPACING="0" CELLPADDING="0">
			<tr height="100%">
			<% if cint(intPercent)=0 then %>
				<td width="*" align="center" bgcolor="dcdcdc">
					<font color="000000">0%</font>
				</td>
			<% else %>
				<td width="<%=intPercent%>%" bgcolor="ff6699" align="center">
					<font color="ffffff"><%=intPercent%>%</font>
				</td>
				<td width="*" align="center" bgcolor="dcdcdc">&nbsp</td>
			<% end if %>
			</tr>
		</table>
		</td></tr></table>
	</td></tr></table>
<% else %>
<script language="JavaScript">
<!--
//画面を閉じる
csExecute(<%=intPercent%>,<%=Request("rdoOrder")%>);
-->
</script>
<% end if%>
	<input type="hidden" name="selGyotaiList" value="<%=Request("selGyotaiList")%>">
	<input type="hidden" name="selTenpoList" value="<%=Request("selTenpoList")%>">
</BODY>
</HTML>
<%
End Sub
%>

<%
function afRowCnt()
'************************************************************************
'*  関数名　　: afRowCnt 
'*  版数　　　: 001
'*  機能概要　: 発注分類選択無しの場合、出力列数をチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim xBuff()
Dim xCnt
Dim xCnt2
Dim xCnt3

	afRowCnt = false
	
	xCnt=1
	xCnt2=1
	xCnt3=1
	if Request("rdoOrder") = "1" then	'業態
		xSql = "SELECT COUNT(*) FROM M_業態発注分類 WHERE 企業CD=" & clng(aglngKigyoCd)
		if Request("selGyotaiList") <> 0 then
			xsql = xsql & " AND 業態CD=" & clng(Request("selGyotaiList"))
		end if
		select case cfGetSearchData(xSql, xCnt, false)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afRowCnt(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
			asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			asDisplayMsg(9)
			exit function
		end select
		'列数ｶｳﾝﾄ
		if clng(xCnt) > 250 then
			asDisplayMsg(10)
			exit function
		end if
		
	else								'店舗
		'*業態発注分類
		xSql = "SELECT COUNT(*) FROM M_業態発注分類 WHERE 企業CD=" & clng(aglngKigyoCd) & " AND 業態CD=" & clng(Request("selGyotaiList"))
		select case cfGetSearchData(xSql, xCnt2, false)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afRowCnt(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
			asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			xCnt2 = 0
			'asDisplayMsg(9)
			'exit function
		end select
		if Request("selTenpoList") = "NOSELECT" then
			xSql = "SELECT COUNT(*) FROM M_店舗 WHERE 企業CD=" & clng(aglngKigyoCd) & " AND 業態CD=" & clng(Request("selGyotaiList"))
			select case cfGetSearchData(xSql, xCnt3, false)
			case SQL_NG
			'エラー
				Call csOutputLogTxt(err.number, "afRowCnt(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
				asDisplayMsg(99)
				exit function
			case SQL_DATA_NONE
			'検索データ無し
				xCnt3 = 0
				'asDisplayMsg(9)
				'exit function
			end select
		end if
		'列数ｶｳﾝﾄ
		xCnt = xCnt2 * xCnt3
		
		'*店舗発注分類
		xSql = "SELECT COUNT(*) FROM M_発注分類 WHERE 企業CD=" & clng(aglngKigyoCd)
		if Request("selTenpoList") <> "NOSELECT" then
			xsql = xsql & " AND 店舗CD=" & clng(Request("selTenpoList"))
		end if
		select case cfGetSearchData(xSql, xCnt2, false)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afRowCnt(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
			asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			xCnt2 = 0
			asDisplayMsg(9)
			exit function
		end select
		'列数ｶｳﾝﾄ
		xCnt = xCnt + xCnt2
		if xCnt > 250 then
			asDisplayMsg(10)
			exit function
		end if
	end if

	'発注分類無し
	if xCnt=0 then
		asDisplayMsg(9)
		exit function		
	end if
	
	afRowCnt = true
	
end function 
%>

<%
function afExtFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: CABファイルの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrKoushin
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FSO				'FileSystemObject

	afExtFile = false 
	
	apstrKoushin = left(agstrDateTime,4) & mid(agstrDateTime,6,2) & mid(agstrDateTime,9,2) & mid(agstrDateTime,12,2) & mid(agstrDateTime,15,2) & mid(agstrDateTime,18,2) 
	ReadDirectory = "c:\tempcab\" & ccur(Session.SessionID) & apstrKoushin & "\"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & agstrFileName & ".cab") then
		exit function
	end if
	
	afExtFile = true
	
end function 
%>

<%
sub asBreakHTML()
'************************************************************************
'*  関数名　　: asBreakHTML 
'*  版数　　　: 001
'*  機能概要　: CABファイル作成処理終了時HTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
    'ﾀﾞｳﾝﾛｰﾄﾞ
%>	
	<body onload="frmSyuturyoku2.submit();">
	<form action="download.asp" method="POST" name="frmSyuturyoku2" target="_self" onsubmit="return false">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="50%" width="100%">
		<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong>ダウンロードファイルの作成が正常に終了しました</strong></font>
			</center>
		</td>
		</tr>
		</table>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="50%" width="100%">
		<tr align="center">
		<td width="50%">
			<input type="button" name="btnBack" value="戻る" onclick="frmBack.submit();" style="width:110px;"></td>
		<td width="50%">
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">
		</td></tr>	
			<input type="hidden" name="hidPhase" value="4">
			<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
			<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
			<input type="hidden" name="selGyotaiList" value="<%=Request("selGyotaiList")%>">
			<input type="hidden" name="selTenpoList" value="<%=Request("selTenpoList")%>">
	</form>
	<!--戻る-->
	<form action="download.asp?hidPhase=0" method="POST" name="frmBack" target="_self"></form>
	</body>
<%
end sub
%>

<%
sub asBreakHTML2()
'************************************************************************
'*  関数名　　: asBreakHTML2
'*  版数　　　: 001
'*  機能概要　: CABファイル作成処理終了時HTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
    'ﾀﾞｳﾝﾛｰﾄﾞ
%>	
	<body onload="frmSyuturyoku2.submit();">
	<form action="download.asp" method="POST" name="frmSyuturyoku2" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidStrExe">
		<input type="hidden" name="hidintCnt" value="10">
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
		<input type="hidden" name="hidErrCd">
		<input type="hidden" name="rdoOrder" value="<%=Request("rdoOrder")%>">
		<input type="hidden" name="selGyotaiList" value="<%=Request("selGyotaiList")%>">
		<input type="hidden" name="selTenpoList" value="<%=Request("selTenpoList")%>">
		<input type="hidden" name="selBunruiList" value="<%=Request("selBunruiList")%>">
		<input type="hidden" name="chkAll" value="<%=Request("chkAll")%>">
	</form>
	</body>
<%
end sub
%>

<%
function afCSVDL()
'************************************************************************
'*  関数名　　: afCSVDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrKoushin
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
DIM FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim aglngTotalData

	apstrKoushin = left(agstrDateTime,4) & mid(agstrDateTime,6,2) & mid(agstrDateTime,9,2) & mid(agstrDateTime,12,2) & mid(agstrDateTime,15,2) & mid(agstrDateTime,18,2) 
	ReadDirectory = "c:\tempcab\" & ccur(Session.SessionID) & apstrKoushin & "\"
	FileNm = agstrFileName & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afCSVDL = false
		exit function
	end if
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	'Response.Buffer = false
	
	afCSVDL = true
	
end function
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 FROM M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	xSql = xSql & " AND	M_店舗.店舗CD=" & aglngTenpoCd
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoKbn(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		asDisplayMsg(1)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql

	afGetGyotai= false
	
	'業態マスタからデータ取得
	if agintTenpoKbn = "1" then '本部
		xSql = "SELECT 業態CD, 業態名称 FROM M_業態"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " UNION SELECT 0, '選択なし' FROM M_業態"
		xSql = xSql & " ORDER BY 1"
	else
		xSql = "SELECT M_店舗.業態CD, M_業態.業態名称"
		xSql = xSql & " FROM M_業態 INNER JOIN M_店舗"
		xSql = xSql & " ON (M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD)"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " AND M_店舗.店舗CD=" & aglngTenpoCd
	end if
	
	agblnGResultFlg=cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotaiTbl,false)		 
	select case agblnGResultFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetGyotai(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		asDisplayMsg(2)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetGyotai= true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql

	afGetTenpo= false
	
	xSql = "SELECT M_店舗.業態CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
    xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
    xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
    xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"
	xSql = xSql & " AND M_店舗.企業CD=" & aglngKigyoCd
	if agintTenpoKbn <> "1" then '店舗
		xSql = xSql & " AND M_店舗.店舗CD=" & aglngTenpoCd
	end if
	xSql = xSql & " ORDER BY 1,2"
		
	agblnTResultFlg=cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)		 
	select case agblnTResultFlg
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpo(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		'検索データ無し
		asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo= true
	
End function
%>

<%
function afGetHacchuBunruiHonbuG()
'************************************************************************
'*  関数名　　: function afGetHacchuBunruiHonbuG() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の業態発注分類データ取得(本部ログイン時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ※業態と店舗の混合
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql 
Dim xTempTbl()
Dim i

	afGetHacchuBunruiHonbuG = false
	
	xSql = "SELECT M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称 "
	xSql = xSql & "FROM M_業態発注分類 "
	xSql = xSql & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd
	
	agblnGHBResultFlg=cfMkArraySearchData(xSql,agintGHBunruiCnt,xTempTbl,false)
	select case agblnGHBResultFlg
	case SQL_SUCCESS
		redim agstrGHBunruiTbl(2,ubound(xTempTbl,2))
		for i=0 to ubound(xTempTbl,2)
			'業態発注分類
			agstrGHBunruiTbl(0,i) = xTempTbl(0,i)
			'agstrGHBunruiTbl(1,i) = "G" & xTempTbl(1,i)
			agstrGHBunruiTbl(1,i) = xTempTbl(1,i)
			agstrGHBunruiTbl(2,i) = "(業態)" & xTempTbl(2,i)
		next
	case SQL_DATA_NONE
	'検索データ無し
		asDisplayMsg(3)
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHacchuBunruiHonbuG(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		asDisplayMsg(99)
		exit function
	end select
		
	afGetHacchuBunruiHonbuG = true
	
End function
%>

<%
function afGetHacchuBunruiHonbuGT()
'************************************************************************
'*  関数名　　: function afGetHacchuBunruiHonbuGT() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の業態/店舗発注分類データ取得(本部ログイン時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ※業態と店舗の混合
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql 
Dim xTempTbl()
Dim i

	afGetHacchuBunruiHonbuGT = false
	
	xSql = "SELECT M_店舗.業態CD,M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,0 "
	xSql = xSql & "FROM M_業態発注分類 RIGHT JOIN M_店舗 "	
	xSql = xSql & "ON (M_業態発注分類.企業CD = M_店舗.企業CD "
	xSql = xSql & "AND M_業態発注分類.業態CD = M_店舗.業態CD) "
    xSql = xSql & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	xSql = xSql & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " "
    xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"

	xSql = xSql & "UNION ALL "
	xSql = xSql & "SELECT M_店舗.業態CD,M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称,1 "
	xSql = xSql & "FROM M_発注分類 INNER JOIN M_店舗 ON "
	xSql = xSql & "(M_店舗.企業CD=M_発注分類.企業CD AND M_店舗.店舗CD=M_発注分類.店舗CD) "
    xSql = xSql & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	xSql = xSql & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " "
    xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"
	xSql = xSql & "ORDER BY 1,2,5,3"
	
	agblnGTHBResultFlg=cfMkArraySearchData(xSql,agintGTHBunruiCnt,xTempTbl,false)
	select case agblnGTHBResultFlg
	case SQL_SUCCESS
		redim agstrGTHBunruiTbl(3,ubound(xTempTbl,2))
		for i=0 to ubound(xTempTbl,2)
			if cint(xTempTbl(4,i)) = 0 then
			'業態発注分類
				agstrGTHBunruiTbl(0,i) = xTempTbl(0,i)
				'agstrGTHBunruiTbl(1,i) = "G" & xTempTbl(2,i)
				agstrGTHBunruiTbl(1,i) = xTempTbl(1,i)
				agstrGTHBunruiTbl(2,i) = xTempTbl(2,i) & "99999"
				agstrGTHBunruiTbl(3,i) = "(業態)" & xTempTbl(3,i)
			else
			'発注分類
				agstrGTHBunruiTbl(0,i) = xTempTbl(0,i)
				agstrGTHBunruiTbl(1,i) = xTempTbl(1,i)
				agstrGTHBunruiTbl(2,i) = xTempTbl(2,i)
				agstrGTHBunruiTbl(3,i) = xTempTbl(3,i)
			end if
		next
	case SQL_DATA_NONE
	'検索データ無し
		asDisplayMsg(3)
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHacchuBunruiHonbuGT(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		asDisplayMsg(99)
		exit function
	end select
		
	afGetHacchuBunruiHonbuGT = true
	
End function
%>

<%
function afGetHacchuBunruiTenpo()
'************************************************************************
'*  関数名　　: function afGetHacchuBunruiTenpo() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の発注分類データ取得(店舗ﾛｸﾞｲﾝ時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ※業態と店舗の混合
'*  更新履歴　: 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql 
Dim xTempTbl()
Dim i

	afGetHacchuBunruiTenpo = false
	
	xSql = "SELECT M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,0 "
	xSql = xSql & "FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xSql = xSql & "AND M_業態発注分類.業態CD = M_店舗.業態CD "
	xSql = xSql & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " "
	xSql = xSql & "AND M_店舗.店舗CD = " & aglngTenpoCd & " " 
	xSql = xSql & "UNION ALL "
	xSql = xSql & "SELECT M_発注分類.発注分類CD,発注分類名称,1 "
	xSql = xSql & "FROM M_発注分類 INNER JOIN M_店舗 ON "
	xSql = xSql & "(M_店舗.企業CD=M_発注分類.企業CD AND M_店舗.店舗CD=M_発注分類.店舗CD) "
	xSql = xSql & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " "
	xSql = xSql & "AND M_発注分類.店舗CD = " & aglngTenpoCd & " " 
	xSql = xSql & "ORDER BY 3,1,2"
	
	agblnGTHBResultFlg=cfMkArraySearchData(xSql,agintGTHBunruiCnt,xTempTbl,false)
	select case agblnGTHBResultFlg
	case SQL_SUCCESS
		redim agstrGTHBunruiTbl(1,ubound(xTempTbl,2))
		for i=0 to ubound(xTempTbl,2)
			if cint(xTempTbl(2,i)) = 0 then
			'業態発注分類
				'agstrGTHBunruiTbl(0,i) = "G" & xTempTbl(0,i)
				agstrGTHBunruiTbl(0,i) = xTempTbl(0,i) & "99999"
				agstrGTHBunruiTbl(1,i) = "(業態)" & xTempTbl(1,i)
			else
			'発注分類
				agstrGTHBunruiTbl(0,i) = xTempTbl(0,i)
				agstrGTHBunruiTbl(1,i) = xTempTbl(1,i)
			end if
		next
	case SQL_DATA_NONE
	'検索データ無し
		asDisplayMsg(3)
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHacchuBunruiTenpo(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf740")
		asDisplayMsg(99)
		exit function
	end select
		
	afGetHacchuBunruiTenpo = true
	
End function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/02/26 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
		case 1
			apstrMsg = "店舗マスタが登録されていません"
		case 2
			apstrMsg = "業態マスタが登録されていません"
		case 3
			apstrMsg = "業態･店舗の発注分類マスタが登録されていません"
		case 9
			apstrMsg = "指定条件に該当する発注分類が存在しません<br>条件を絞って再度実行してください"
		case 10
			apstrMsg = "出力列数が250列を超えています<br>条件を絞って再度実行してください"
		case 11
			apstrMsg = "ダウンロードデータがありませんでした"
		case 12
			apstrMsg = "cabファイル作成処理に失敗しました"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="50%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center>
		</td>
	</tr>
	</table>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="50%" width="100%">
	<% select case apintMsgCd %>
	<% case 9, 10, 11, 12 %>
	<tr align="center">
	<td width="50%">
		<input type="button" name="btnBack" value="戻る" onclick="frmBack.submit();" style="width:110px;"></td>
	<td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">
	</td></tr>	
	<!--戻る-->
	<form action="download.asp?hidPhase=0" method="POST" name="frmBack" target="_self"></form>
	<% case else %>
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">
	</td></tr>
	<% end select %>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>
<%
end sub
%>			
