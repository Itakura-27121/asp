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
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業者食材一覧の一覧
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2001/12/14 Ver 002 版数を002とする,区分表示内容変更,ダウンロード部分変更  by 宮城
'*  更新履歴　　　: 2005/08/17 Rev5.8.17 表示項目に単価適用区分を追加 by 安倍
'*  更新履歴　　　: 2011/02/01 Rev11.2.1 食材ｱｯﾌﾟﾛｰﾄﾞの2重押下防止  by 土井
'*  更新履歴　　　: Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'************************************************************************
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
//-->
</script>
</head>

<%
	'変数宣言
	Dim agselectKigyoCd			'選択企業CD
	Dim aglngKigyoCd			'仕入先CD(ﾛｸﾞｲﾝ企業)
	Dim agstrSyokuzaiData()		'食材データ収納配列
	Dim aglngSyokuzaiCnt		'食材データ件数
	Dim agstrResultFlg			'検索結果
	Dim aglngRcdNum				'レコード位置
	Dim agintKensakuHoukou		'検索方向
	Dim agintKousinFlg			'更新ﾌﾗｸﾞ
	Dim agintUnMatch
	Dim agblnNoCd
	Dim agblnNosyonin
	Dim agblnSyonin
	Dim agblnNoChk
	Dim agstrDate
	Dim agintPhase				'ｺﾏﾝﾄﾞﾌｪｰｽﾞ
	Dim agstrChofukuData()		'重複データ
	Dim aglngChofukuCnt			'重複データ数
	Dim agstrWhere				'Where文		2001/12/14	miyagi
	
	'定数宣言
	Dim HYOUJI_KENSU      '表示件数			 	
	
	'メイン
	call Main


Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'変数セット
	aglngKigyoCd = Session("Wk_ComCD")					'ﾛｸﾞｲﾝ企業
	agselectKigyoCd = Request("selKigyo")				'選択企業
	agintUnMatch = Request("chkUnMatch")				'単価ｱﾝﾏｯﾁ分
	agblnNoCd = Request("chkNoCd")						'業者食材未入力分
	agblnNosyonin = Request("chkNosyonin")				'企業未承認分
	agblnSyonin = Request("chkSyonin")					'企業承認分
	agblnNoChk = Request("chkNoChk")					'未確認分
	agintKousinFlg = cint(Request("hidKousinFlg"))		'更新ﾌﾗｸﾞ
	agstrDate = Request("hidDate")						'対象期間
	HYOUJI_KENSU = ccur(request("selKensu"))
	
	select case Request("DownLoadFlg")
	case "1"
	'ﾀﾞｳﾝﾛｰﾄﾞ
		call asSet_DownLoadFile	
		exit sub
	case "2"
		call asUpLoad
		exit sub
	end select
%>
<script Language="JavaScript">
<!--
<%
	call csFuncIsBlank
	call csFuncChkSyokuzaiCd
%>

function asSetKakunin(apintIdx)
{
	if (frmChgPage.chkKakunin.length>1){
		if (frmChgPage.chkKakunin[apintIdx].checked){
			frmChgPage.hidKakunin[apintIdx].value=1;}
		else{
			frmChgPage.hidKakunin[apintIdx].value=0;}}
	else{
		if (frmChgPage.chkKakunin.checked){
			frmChgPage.hidKakunin.value=1;}
		else{
			frmChgPage.hidKakunin.value=0;}}
}	
//更新確認
function asChkUpd(apHoukou)
{
var xIdx;
var xUpdFlg;

	frmChgPage.hidKensakuHoukou.value=apHoukou;		//検索方向セット
	frmChgPage.action="list.asp";
	
	if (frmChgPage.chkKakunin.length>1){

		xUpdFlg=0;
		xIdx=0;
		do{
			if (frmChgPage.chkKakunin[xIdx].checked==true){
				xUpdFlg=1;
				break;}
			xIdx++;}
		while (xIdx < frmChgPage.chkKakunin.length);
	
		if (xUpdFlg==1){
			if (confirm("更新して改ページします、よろしいですか？")){
				if (asKousin()==false){return false;}}
			else{
				frmChgPage.hidKousinFlg.value=0;}}}
	else{
		if (frmChgPage.chkKakunin.checked==true){
			if (confirm("更新して改ページします、よろしいですか？")){
				if (asKousin()==false){return false;}}
			else{
				frmChgPage.hidKousinFlg.value=0;}}}
	frmChgPage.submit();
}

//更新対象存在ﾁｪｯｸ
function asChkUpdSel()
{
var xIdx;
var xUpdFlg;
	
	if (frmChgPage.chkKakunin.length>1){

		xUpdFlg=0;
		xIdx=0;
		do{
			if (frmChgPage.chkKakunin[xIdx].checked==true){
				xUpdFlg=1;
				break;}
			xIdx++;}
		while (xIdx < frmChgPage.chkKakunin.length);
	
		if (xUpdFlg==1){
			if (asKousin()==false){return false;}}
		else{
			alert("更新対象を選択してください");
			return false;}
		return true;}
	else{
		if (frmChgPage.chkKakunin.checked==true){
			if (asKousin()==false){return false;}}
		else{
			alert("更新対象を選択してください");
			return false;}
		return true;}
	frmChgPage.submit();
}
//更新ﾁｪｯｸ(ﾃﾞｰﾀﾁｪｯｸ)
function asKousin()
{
var xIdx;

	frmChgPage.hidKousinFlg.value=1;
	if (frmChgPage.chkKakunin.length>1){
		xIdx=0;
		do{
			if (frmChgPage.chkKakunin[xIdx].checked==true){
				if (csFuncIsBlank(frmChgPage.hidSyokuzaiCd[xIdx],"業者食材ｺｰﾄﾞ")==false){
				return false;}}
			xIdx++;}
		while (xIdx < frmChgPage.chkKakunin.length);}
	
	else{
		if (frmChgPage.chkKakunin.checked==true) {
			if (csFuncIsBlank(frmChgPage.hidSyokuzaiCd,"業者食材ｺｰﾄﾞ")==false){
				return false;}}
	}
	return true;
}

//ｺｰﾄﾞﾁｪｯｸ
function asWinOpenChk(aplngID,apCtl)
{
	if (csFuncChkSyokuzaiCd(apCtl,'業者食材ｺｰﾄﾞ',true)){
		parent.fraTitle.asOpenWin(aplngID,apCtl.value);}
}
//全選択、全選択解除
function Zensentaku(xFlg){
	if (frmChgPage.chkKakunin.length>1){
		var i=0;
		if (xFlg==0){
			do{
				if (document.frmChgPage.chkKakunin[i].type=='checkbox'){
					frmChgPage.chkKakunin[i].checked=true;
					frmChgPage.hidKakunin[i].value=1;
				}
				i = i + 1;
			}while (window.frmChgPage.chkKakunin[i]);
		}else{
			do{
				if (document.frmChgPage.chkKakunin[i].type=='checkbox'){
					frmChgPage.chkKakunin[i].checked=false;
					frmChgPage.hidKakunin[i].value=0;
				}
				i = i + 1;
			}while (window.frmChgPage.chkKakunin[i]);
		}}
	else{
		if (xFlg==0){
			if (document.frmChgPage.chkKakunin.type=='checkbox'){
				frmChgPage.chkKakunin.checked=true;
				frmChgPage.hidKakunin.value=1;
			}}			
		else{
			if (document.frmChgPage.chkKakunin.type=='checkbox'){
				frmChgPage.chkKakunin.checked=false;
				frmChgPage.hidKakunin.value=0;
			}}
	}			
}

//全選択、全選択解除使用可能チェック
function ZensentakubtnChk(){
	if (frmChgPage.chkKakunin.length>1){
		var i=0;
		do{
			if (document.frmChgPage.chkKakunin[i].type=='checkbox'){
				return;}
			i = i + 1;
		}while (window.frmChgPage.chkKakunin[i]);
		btnZensentaku.disabled = true;
		btnZensentakuKaijo.disabled = true;}
	else{
		if (document.frmChgPage.chkKakunin.type=='checkbox'){
				return;}
		btnZensentaku.disabled = true;
		btnZensentakuKaijo.disabled = true;}		
}

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	document.frmChgPage.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	asChkUpd(1);
}
//-->
</script>
<%	
	select case agintKousinFlg 
	case 0
	'更新無し
		call asGetData
	case 1
	'更新有り(改ページﾎﾞﾀﾝ)
		if (asUpdData) then
			call asGetData
		end if
	case 2
	'更新有り(更新ﾎﾞﾀﾝ)
		if (asUpdData) then
			call asDisplayMsg(9)
		end if
	case 3
	'一括確認
		if afIkkatuKakunin=false then
			call asDisplayMsg(99)
		end if
	end select
	
end sub
%>
<%
Sub asUpLoad()
'************************************************************************
'*  関数名　　: asUpLoad() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/24 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apstrDir
Dim apTempDir	

	apTempDir = cfSetDatetime()
	apTempDir = left(apTempDir,4) & Mid(apTempDir,6,2) & Mid(apTempDir,9,2) & Mid(apTempDir,12,2) & Mid(apTempDir,15,2) & right(apTempDir,2)

	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(99)
		exit sub
	end if
	
	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(4)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "M_Gsyokuzai"
	
%>
<script language="JavaScript">
//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile = document.frmUpLoad.uploadFile1.value;
	var apFileLen = apFile.length;
    var apPathLen = apFile.length - 15;
    var apFileNm = apFile.substring(apPathLen,apFileLen);
    
	if (apFile == ""){
	   alert("ファイル名を入力してください！");
	   return;}
	if (apFileNm != 'M_Gsyokuzai.csv'){
	   alert("ファイル名が<M_Gsyokuzai.csv>ではありません！");}
	else{
	   document.frmUpLoad.submit1.disabled = true;	//Rev 11.2.1 add 送信ﾎﾞﾀﾝの2重ｸﾘｯｸ防止
	   document.frmUpLoad.submit();}
	return;
}
//-->
</script>

<body onload="frmCommand.submit();">
	<table border=0 width=100% height=100%>
	<form enctype="multipart/form-data"  method="post" id="idUpLoad" name="frmUpLoad"
	action="../../common/upload.asp">
	 
	<tr><td align=center valign=center>
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="file" name="uploadFile1" style="width:300"></td></tr></table>
			<br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="resInput"></td>
		</center>
	</form>
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	</td></table>
	</body>
</html>
<%
end sub
%>

<%
function asUpdData()
'************************************************************************
'*  関数名　　: asUpdData() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 山村
'*            : 2005/08/18 Rev5.8.17 更新クエリを書き直し by 安倍
'************************************************************************
Dim apintKoushin		'更新ﾌﾗｸﾞ
Dim apintSyokuzaiCd		'業者食材CD
Dim aplngSyokuzaiID		'食材ID
Dim aplngKigyoCd		'企業CD
Dim apintIdx			'ｶｳﾝﾀ
Dim apintErrcd			'ｴﾗｰｺｰﾄﾞ
Dim apintFlg

	asUpdData = false			'戻り値初期化
	
	'ﾁｪｯｸﾎﾞｯｸｽ入力ﾁｪｯｸ
	if trim(Replace(Request("chkKakunin"),",",""))="" then 
		asUpdData=true
		exit function
	end if
	
	apintKoushin = Split(Request("hidKakunin"),",")			'更新ﾌﾗｸﾞ(確認ﾁｪｯｸﾎﾞｯｸｽ)
	apintSyokuzaiCd = Split(Request("hidSyokuzaiCd"),",")	'食材ｺｰﾄﾞ
	aplngSyokuzaiID = Split(Request("hidID"),",")			'食材ID
	aplngKigyoCd = Split(Request("hidKigyoCd"),",")			'企業CD

	'データ重複チェック
	xStr = "SELECT 食材ID,業者食材CD,企業CD FROM M_業者企業食材 WHERE 業者CD = " & aglngKigyoCd  & " AND ("
	apintIdx=0
	apintFlg=0
	Do until apintIdx > ubound(apintKoushin)
		if trim(apintKoushin(apintIdx))="1" then
			if apintFlg > 0 then
				xStr = xStr & " OR "
			end if	
			xStr = xStr &  "(食材ID NOT IN(" & trim(aplngSyokuzaiID(apintIdx)) & ")" & _
				   " AND 業者食材CD = '" & trim(apintSyokuzaiCd(apintIdx)) & "'" & _
				   " AND 企業CD = " & trim(aplngKigyoCd(apintIdx)) & ")"
			apintFlg=apintFlg+1
		end if
		apintIdx=apintIdx+1	
	loop
	
	xStr = xStr & ")"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngChofukuCnt,agstrChofukuData,true)
	
	select case agstrResultFlg
	case SQL_SUCCESS
		call asDisplayMsg(3)		'重複データ有り
		exit function		
	case SQL_NG			
		call asDisplayMsg(99)		'DBエラー時の処理
		exit function
	end select

on error resume next

	'データベース接続
	if not(cfConnectDatabase) then exit function 

	objConn.BeginTrans
	apintIdx=0
	Do until apintIdx > ubound(apintKoushin)
		if trim(apintKoushin(apintIdx))="1" then
			'ｱｯﾌﾟﾃﾞｰﾄ
			xStr = "UPDATE M_業者企業食材 "
			xStr = xStr & " SET 企業更新ﾌﾗｸﾞ = 0,業者食材CD = '" & trim(apintSyokuzaiCd(apintIdx)) & "', "
			xStr = xStr & " 業者新単価開始日 = M_業者企業食材.新単価開始日, "
			xStr = xStr & " 業者本部旧売価 = M_業者企業食材.本部旧売価, "
			xStr = xStr & " 業者本部新売価 = M_業者企業食材.本部新売価, "
			xStr = xStr & " 業者店舗旧売価 = M_業者企業食材.店舗旧売価, "
			xStr = xStr & " 業者店舗新売価 = M_業者企業食材.店舗新売価, "
			xStr = xStr & " 業者店舗旧単価適用区分 = M_業者企業食材.店舗旧単価適用区分, "
			xStr = xStr & " 業者店舗新単価適用区分 = M_業者企業食材.店舗新単価適用区分, "
			xStr = xStr & " 業者相場品区分 = M_業者企業食材.相場品区分, "
			xStr = xStr & " 業者単価単位 = M_業者企業食材.単価単位, "
			xStr = xStr & " 業者発注入数 = M_業者企業食材.発注入数, "
			xStr = xStr & " 業者発注単位 = M_業者企業食材.発注単位, "
			xStr = xStr & " 業者消費税区分 = M_業者企業食材.消費税区分, "
			xStr = xStr & " 業者発注区分 = M_業者企業食材.発注区分, "
			xStr = xStr & " 業者物流区分 = M_業者企業食材.物流区分, "
			xStr = xStr & " 大分類CD = CASE WHEN M_企業食材.大分類CD IS NULL OR 業者委任ﾌﾗｸﾞ = 0 OR 業者委任ﾌﾗｸﾞ IS NULL THEN "
			xStr = xStr & " M_業者企業食材.大分類CD ELSE M_企業食材.大分類CD END, "
			xStr = xStr & " 中分類CD = CASE WHEN M_企業食材.中分類CD IS NULL OR 業者委任ﾌﾗｸﾞ = 0 OR 業者委任ﾌﾗｸﾞ IS NULL THEN "
			xStr = xStr & " M_業者企業食材.中分類CD ELSE M_企業食材.中分類CD END, "
			xStr = xStr & " 企業食材名称 = CASE WHEN M_企業食材.企業食材名称 IS NULL OR 業者委任ﾌﾗｸﾞ = 0 THEN "
			xStr = xStr & " M_業者企業食材.企業食材名称 ELSE M_企業食材.企業食材名称 END, "
			xStr = xStr & " 企業食材ｶﾅ名称 = CASE WHEN M_企業食材.企業食材ｶﾅ名称 IS NULL OR 業者委任ﾌﾗｸﾞ = 0 THEN "
			xStr = xStr & " M_業者企業食材.企業食材ｶﾅ名称 ELSE M_企業食材.企業食材ｶﾅ名称 END, "
			xStr = xStr & " 業者新二次店開始日 = M_業者企業食材.新二次店開始日, "
			xStr = xStr & " 業者二次店仕入先CD = M_業者企業食材.二次店仕入先CD, "
			xStr = xStr & " 業者新二次店仕入先CD = M_業者企業食材.新二次店仕入先CD, "
			xStr = xStr & " 登録日付 = (CASE WHEN 登録日付 IS NULL THEN 企業反映日付 ELSE 登録日付 END), "
			xStr = xStr & " 修正日付 = (CASE WHEN 登録日付 IS NULL THEN NULL ELSE 企業反映日付 END), "
			xStr = xStr & " 登録ﾕｰｻﾞID = (CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 登録ﾕｰｻﾞID END), "
			xStr = xStr & " 修正ﾕｰｻﾞID = (CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN NULL ELSE '" & Session("LogonID") & "' END),"
			'2011/3/1 対応漏れ分追加
			xStr = xStr & " 業者取扱開始日=取扱開始日,"
			xStr = xStr & " 業者取扱終了日=取扱終了日"
			
			xStr = xStr & " FROM M_業者企業食材 "
			xStr = xStr & " LEFT JOIN M_企業食材 ON M_業者企業食材.企業CD = M_企業食材.企業CD AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
			xStr = xStr & " LEFT JOIN VM_企業仕入先 ON M_業者企業食材.企業CD = VM_企業仕入先.企業CD AND M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD "
			xStr = xStr & " WHERE 食材ID = " & ccur(aplngSyokuzaiID(apintIdx))

			objConn.Execute (xStr)
			
			apintErrcd = ERR.NUMBER
			If apintErrcd = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(1,xStr,1,apintErrcd,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(1,xStr,0,apintErrcd,ERR.DESCRIPTION,FALSE)
				exit do
			End If
		end if

		apintIdx=apintIdx+1
	loop
	
	if apintErrcd<>0 then
		objConn.RollbackTrans
	else
		objConn.CommitTrans
		asUpdData = true		'戻り値セット
	end if
	
	call cfCloseDatabase
	
end function	
%>

<%
sub asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*            : 2005/08/17 Rev5.8.17 表示項目に単価適用区分を追加 by 安倍
'*            : Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'************************************************************************
Dim apstrWhere	'検索条件

	'WHERE文作成
	if agselectKigyoCd = "NOSELECT" then
		apstrWhere = "WHERE 業者CD = " & aglngKigyoCd & " " 
	else
		apstrWhere = "WHERE 業者CD = " & aglngKigyoCd & " AND M_業者企業食材.企業CD IN (" & agselectKigyoCd & ") "
	end if
	
	apstrWhere = apstrWhere + "AND ((企業反映日付 IS NOT NULL AND 企業反映日付 >= '" & agstrDate & "') OR ((CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) >= '" & agstrDate & "' OR 登録日付 IS NULL)) " 
	
	if agintUnMatch="on" then
		apstrWhere = apstrWhere & "AND (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR "
		apstrWhere = apstrWhere & " 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価 OR 業者新単価開始日<>新単価開始日 OR "
		apstrWhere = apstrWhere & " 業者店舗旧単価適用区分 <> 店舗旧単価適用区分 OR "
		apstrWhere = apstrWhere & " 業者店舗新単価適用区分 <> 店舗新単価適用区分) "
	end if
	if agblnNoCd="on" then
		apstrWhere = apstrWhere & "AND (業者食材CD IS NULL OR 業者食材CD='') "
	end if
	if not(agblnNosyonin="on" and agblnSyonin="on") then
		if agblnNosyonin="on" then
			apstrWhere = apstrWhere & "AND (企業反映日付 < (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) OR 企業反映日付 IS NULL) "
		end if
		if agblnSyonin="on" then 
			apstrWhere = apstrWhere & "AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) OR 登録日付 IS NULL) "
		end if
	end if
	if agblnNoChk="on" then
		apstrWhere = apstrWhere & "AND 企業更新ﾌﾗｸﾞ = 1 "
	end if

    '取扱食材
    Select Case Request.Form("rdoDispExpire")
    Case "1"    '取扱中
        apstrWhere = apstrWhere & " AND M_業者企業食材.取扱終了日 >= CONVERT(VARCHAR, GETDATE(), 111)"
    Case "2"    '取扱終了
        apstrWhere = apstrWhere & " AND M_業者企業食材.取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111)"
    End Select
		   
	'SQL作成
	xStr = "SELECT M_業者企業食材.食材ID,業者食材CD,substring(convert(text,業者食材名称),1,44),業者食材ｶﾅ名称,substring(convert(text,規格),1,20)," & _
		   "       M_業者企業食材.企業CD,企業略称,M_業者企業食材.企業食材CD," & _
		   "	   CASE WHEN M_企業食材.企業CD IS NULL THEN" & _
		   "	   M_業者企業食材.企業食材名称 ELSE " & _ 
		   "	   CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END)))" & _
		   "	   THEN M_企業食材.企業食材名称 ELSE M_業者企業食材.企業食材名称 END END AS 企業食材名称," 
	xStr = xStr & "取扱開始日,取扱終了日,業者本部旧売価,業者店舗旧売価," & _
		   "       業者新単価開始日,業者本部新売価,業者店舗新売価," & _
		   "       本部旧売価,店舗旧売価,新単価開始日,本部新売価,店舗新売価," & _
		   "       M_単価単位.単位名称,M_発注単位.単位名称,業者発注入数,M_業者企業食材.業者消費税区分,業者発注区分,業者物流区分,企業更新ﾌﾗｸﾞ, "
'' upd-sta 2005/10/05 by H.Abe 不具合対応
	xStr = xStr & " CASE WHEN 業者本部旧売価 <> 本部旧売価 OR "
	xStr = xStr & "           業者本部新売価 <> 本部新売価 OR "
	xStr = xStr & "           業者店舗旧売価 <> 店舗旧売価 OR "
	xStr = xStr & "           業者店舗新売価 <> 店舗新売価 OR "
	xStr = xStr & "           業者新単価開始日 <> 新単価開始日 OR "
	xStr = xStr & "           M_業者企業食材.業者店舗旧単価適用区分 <> M_業者企業食材.店舗旧単価適用区分 OR "
	xStr = xStr & "           M_業者企業食材.業者店舗新単価適用区分 <> M_業者企業食材.店舗新単価適用区分 "
	xStr = xStr & " THEN 'UNMATCH' ELSE 'MATCH' END, "
''		   "       CASE WHEN (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価 OR 業者新単価開始日<>新単価開始日) " & _
''		   "       THEN 'UNMATCH' ELSE 'MATCH' END,"
'' upd-end 2005/10/05 by H.Abe
	xStr = xStr & " CASE WHEN (企業反映日付 < (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END)) OR 企業反映日付 IS NULL THEN '未' ELSE '済' END, " & _
		   "	   CASE WHEN 諸口区分=1 THEN '諸口' ELSE CASE WHEN 相場品区分=1 THEN '相場品(通常)' ELSE CASE WHEN 相場品区分=2 THEN '相場品' ELSE '通常品' END END END, " & _
		   "	   CASE WHEN 諸口区分=1 THEN '諸口' ELSE CASE WHEN 業者相場品区分=1 THEN '相場品(通常)' ELSE CASE WHEN 業者相場品区分=2 THEN '相場品' ELSE '通常品' END END END, " & _
		   "       M_企業単価単位.単位名称,M_企業発注単位.単位名称,M_業者企業食材.発注単位,M_業者企業食材.発注入数,M_業者企業食材.消費税区分,M_業者企業食材.発注区分, " & _
		   "       M_業者企業食材.物流区分 "	
		   
	'02/03/29 MIYAGI
	xStr = xStr & ",CASE WHEN M_企業食材.企業CD IS NULL THEN"
	xStr = xStr & " M_大分類.大分類名称 ELSE " 
	xStr = xStr & " CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END)))"
	xStr = xStr & " THEN M_企業食材.大分類名称 ELSE M_大分類.大分類名称 END END AS 大分類名称"
	xStr = xStr & ",CASE WHEN M_企業食材.企業CD IS NULL THEN"
	xStr = xStr & " M_中分類.中分類名称 ELSE " 
	xStr = xStr & " CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END)))"
	xStr = xStr & " THEN M_企業食材.中分類名称 ELSE M_中分類.中分類名称 END END AS 中分類名称"
'	xStr = xStr & ",CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN"
'	xStr = xStr & " CASE WHEN M_大分類.大分類名称 = M_企業食材.大分類名称 THEN M_大分類.大分類名称 ELSE M_企業食材.大分類名称 END"
'	xStr = xStr & " ELSE M_大分類.大分類名称 END AS 大分類名称"
'	xStr = xStr & ",CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN"
'	xStr = xStr & " CASE WHEN M_中分類.中分類名称 = M_企業食材.中分類名称 THEN M_中分類.中分類名称 ELSE M_企業食材.中分類名称 END"
'	xStr = xStr & " ELSE M_中分類.中分類名称 END AS 中分類名称"
	xStr = xStr & ",CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN"
	xStr = xStr & " CASE WHEN M_業者企業食材.企業食材名称 = M_企業食材.企業食材名称 THEN 0 ELSE 1 END "
	xStr = xStr & " ELSE 0 END AS 食材FLG"
	xStr = xStr & ",CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN"
	xStr = xStr & " CASE WHEN M_大分類.大分類名称 = M_企業食材.大分類名称 THEN  0 ELSE 1 END "
	xStr = xStr & " ELSE 0 END AS 大分類FLG"
	xStr = xStr & ",CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN"
	xStr = xStr & " CASE WHEN M_中分類.中分類名称 = M_企業食材.中分類名称 THEN  0 ELSE 1 END "
	xStr = xStr & " ELSE 0 END AS 中分類FLG "
	xStr = xStr & ", M_業者企業食材.業者店舗旧単価適用区分 "
	xStr = xStr & ", M_業者企業食材.業者店舗新単価適用区分 "
	xStr = xStr & ", M_業者企業食材.店舗旧単価適用区分 "
	xStr = xStr & ", M_業者企業食材.店舗新単価適用区分 "
		  
	xStr = xStr & "FROM ((((M_業者企業食材 LEFT JOIN M_企業 ON M_業者企業食材.企業CD=M_企業.企業CD) " & _
				  "LEFT JOIN M_単位 AS M_単価単位 ON M_単価単位.単位CD=M_業者企業食材.業者単価単位) " & _
				  "LEFT JOIN M_単位 AS M_発注単位 ON M_発注単位.単位CD=M_業者企業食材.業者発注単位) " & _
				  "LEFT JOIN M_単位 AS M_企業単価単位 ON M_企業単価単位.単位CD=M_業者企業食材.単価単位) " & _
				  "LEFT JOIN M_単位 AS M_企業発注単位 ON M_企業発注単位.単位CD=M_業者企業食材.発注単位 " 
				  
	'02/03/29 MIYAGI
	xStr = xStr & " LEFT JOIN M_大分類 ON  M_業者企業食材.企業CD=M_大分類.企業CD " & _
				  " AND M_業者企業食材.大分類CD=M_大分類.大分類CD " & _
				  " LEFT JOIN M_中分類 ON  M_業者企業食材.企業CD=M_中分類.企業CD " & _
				  " AND M_業者企業食材.大分類CD=M_中分類.大分類CD AND M_業者企業食材.中分類CD=M_中分類.中分類CD " & _
				  " LEFT JOIN (SELECT M_企業食材.*,M_大分類.大分類名称,M_中分類.中分類名称 FROM M_企業食材 " & _
				  " LEFT JOIN M_大分類 ON  M_企業食材.企業CD=M_大分類.企業CD " & _
				  " AND M_企業食材.大分類CD=M_大分類.大分類CD " & _
				  "	LEFT JOIN M_中分類 ON  M_企業食材.企業CD=M_中分類.企業CD " & _
				  " AND M_企業食材.大分類CD=M_中分類.大分類CD AND M_企業食材.中分類CD=M_中分類.中分類CD) AS M_企業食材 " & _
				  " ON M_業者企業食材.企業CD = M_企業食材.企業CD " & _
				  " AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD " & _
				  " LEFT JOIN M_企業仕入先 on M_業者企業食材.企業CD = M_企業仕入先.企業CD " & _
				  " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "
				  
	xStr = xStr & apstrWhere 
	xStr = xStr & "ORDER BY M_業者企業食材.企業CD,業者食材CD"

'	xStr = "SELECT 食材ID,業者食材CD,業者食材名称,業者食材ｶﾅ名称,規格," & _
'		   "       M_業者企業食材.企業CD,企業略称,企業食材CD,企業食材名称," & _
'		   "       取扱開始日,取扱終了日,業者本部旧売価,業者店舗旧売価," & _
'		   "       業者新単価開始日,業者本部新売価,業者店舗新売価," & _
'		   "       本部旧売価,店舗旧売価,新単価開始日,本部新売価,店舗新売価," & _
'		   "       M_単価単位.単位名称,M_発注単位.単位名称,発注入数,M_業者企業食材.消費税区分,発注区分,物流区分,企業更新ﾌﾗｸﾞ, " & _
'		   "       CASE WHEN (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価) " & _
'		   "       THEN 'UNMATCH' ELSE 'MATCH' END," & _ 
'		   "	   CASE WHEN (企業反映日付 < (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END)) OR 企業反映日付 IS NULL THEN '未' ELSE '済' END, " & _
'		   "	   CASE WHEN 諸口区分=1 THEN '諸口' ELSE CASE WHEN 相場品区分=1 THEN '相場品(通常)' ELSE CASE WHEN 相場品区分=2 THEN '相場品' ELSE '通常品' END END END, " & _
'		   "	   CASE WHEN 諸口区分=1 THEN '諸口' ELSE CASE WHEN 業者相場品区分=1 THEN '相場品(通常)' ELSE CASE WHEN 業者相場品区分=2 THEN '相場品' ELSE '通常品' END END END "
'	xStr = xStr & "FROM ((M_業者企業食材 LEFT JOIN M_企業 ON M_業者企業食材.企業CD=M_企業.企業CD) " & _
'				  "LEFT JOIN M_単位 AS M_単価単位 ON M_単価単位.単位CD=M_業者企業食材.単価単位) " & _
'				  "LEFT JOIN M_単位 AS M_発注単位 ON M_発注単位.単位CD=M_業者企業食材.発注単位 " 
'	xStr = xStr & apstrWhere 
'	xStr = xStr & "ORDER BY M_業者企業食材.企業CD,業者食材CD"
	
	aglngRcdNum = Request("hidRcdNumber")
	agintKensakuHoukou = Request("hidKensakuHoukou")
	if aglngRcdNum = "" then aglngRcdNum = 0
	if agintKensakuHoukou = "" then agintKensakuHoukou = 0
'	Response.Write xStr
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,HYOUJI_KENSU,aglngRcdNum,aglngSyokuzaiCnt,agstrSyokuzaiData,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE	
		call asDisplayMsg(1)		'データ無し処理
	case SQL_DATA_DEL	
		call asDisplayMsg(2)		'他ユーザからのデータ削除時の処理
	case SQL_NG			
		call asDisplayMsg(99)		'DBエラー時の処理
	case else			
		call asEditHTML				'HTML文作成
	end select

%>
</body>
</html>
<%	
end sub	
%>



<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*            : 2005/08/18 Rev5.8.17 ページ移動セレクトボックスを追加 by 安倍
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim apintIdx

	agintPhase = 2
%>
<body onload="frmCommand.submit();ZensentakubtnChk();">
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn = ""
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='asChkUpd(2);' style='HEIGHT: 22px; WIDTH: 70px'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='asChkUpd(1);' style='HEIGHT: 22px; WIDTH: 70px'>"
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='asChkUpd(2);' style='HEIGHT: 22px; WIDTH: 70px'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='asChkUpd(1);' style='HEIGHT: 22px; WIDTH: 70px'>"
		apblnBackBtn = ""
	end select
	
	%>
	<table width=100% height="<%=(ubound(agstrSyokuzaiData,2) + 1) * 22 + ubound(agstrSyokuzaiData,2) + 1 + 80%>px" align=center>
	<tr><td width=560px>
	<div id="Layer_Left" style="position:absolute; width:100%; height:100%; z-index:1; left: 5px; top: 5px;">
	<table WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<tr>
			<td NOWRAP align=center height=20px valign=middle>
			<input type=button value='全選択' name='btnZensentaku' onclick='Zensentaku(0);' style="HEIGHT: 20px; WIDTH: 55px"></td>
			<td NOWRAP align=center height=20px valign=middle>
			<input type=button value='全選択解除' name='btnZensentakuKaijo' onclick='Zensentaku(1);' style="HEIGHT: 20px; WIDTH: 80px"></td>
			<td NOWRAP align=center height=20px valign=middle width="25%">
			<%=apblnBackBtn%></td>
			<td width=50% align=center>
			<table WIDTH=280px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
			<tr>
				<td width=100% height=20px align=center bgcolor=<%=MASTER_TABLE_TITLE%>>
					<font color=white>件数：</font>
					<font color=white><STRONG><% = aglngSyokuzaiCnt %></STRONG></font>
					<font color=white>件</font>
					<select name="selPage" onChange="afMovePage(<%=HYOUJI_KENSU%>,this.value);">
				<%	For apintIdx = 1 To CLng((CLng(aglngSyokuzaiCnt) + HYOUJI_KENSU - 1) \ HYOUJI_KENSU) 
						If apintIdx = CLng(aglngRcdNum / HYOUJI_KENSU + 1) Then	
				%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
				<%		Else %>
							<option value="<%=apintIdx%>"><%=apintIdx%></option>
				<%		End If %>
				<%	Next %>
					</select>
					<font color="white">（<% = aglngRcdNum/HYOUJI_KENSU+1%> / <% = (aglngSyokuzaiCnt+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT>
				</td>
			</tr></table></td>
			<td NOWRAP align=center height=20px valign=middle width="25%">
			<%=apblnNextBtn%></td>
	</tr></table>
	<%
	
	'結果表示	
	call asListHTML_Main
		%>
	<form action="command.asp?hidCommandPhase=<%= agintPhase%>" method="post" name="frmCommand" target="fraCommand"></form>
<%
end sub
%>

<%
Sub asListHTML_Main()
'************************************************************************
'*  関数名　　: asListHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　: Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'************************************************************************
Dim aplngIdx	'ループカウンタ
Dim apstrHTML	'確認部HTML
Dim apstrColor	'bgcolor
Dim apstrText

	%>
	<!--明細-->
	<table WIDTH="560px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action="javascript:void(0);" method="post" name="frmChgPage" target="fraList">
	<!--ﾍｯﾀﾞｰ部-->
	<tr height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="6%" nowrap><font color="white">確認</font>
		<input type="hidden" name="hidKousinFlg" value=1>
		<input type="hidden" name="chkUnMatch" value=<% = agintUnMatch %>>
		<input type="hidden" name="chkNoCd" value=<% = agblnNoCd %>>
		<input type="hidden" name="chkNosyonin" value=<% = agblnNosyonin %>>
		<input type="hidden" name="chkSyonin" value=<% = agblnSyonin %>>
		<input type="hidden" name="chkNoChk" value=<% = agblnNoChk %>>
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="DownLoadFlg">
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="hidDate" value=<% = agstrDate %>>
		<input type="hidden" name="selKigyo" value="<% = agselectKigyoCd %>">
		<input type="hidden" name="selKensu" value="<%=HYOUJI_KENSU%>"></td>
		<input type="hidden" name="rdoDispExpire" value="<%=Request.Form("rdoDispExpire")%>"></td>
		<td width="18%" nowrap><font color="white">業者食材ｺｰﾄﾞ</font></td>
		<td width="49%" nowrap><font color="white">業者食材名</font></td>
		<td width="27%" nowrap><font color="white">規格</font></td>
	</tr>
	<%
	aplngIdx = 0
	Do until aplngIdx > ubound(agstrSyokuzaiData,2)
		
		if ubound(agstrSyokuzaiData,2)=0 then
			apstrText=""
		else
			apstrText="[" & aplngIdx & "]"
		end if
		'確認済みﾁｪｯｸ	
		if agstrSyokuzaiData(27,aplngIdx) = "0" then
			'企業承認チェック
			if agstrSyokuzaiData(29,aplngIdx) = "未" then
				apstrColor = MASTER_TABLE_FIELD
			else
				apstrColor = "Khaki"
			end if
			apstrHTML = "<input type=hidden name=chkKakunin>" & agstrSyokuzaiData(29,aplngIdx) & "</td>"
		else
		'食材名称(ｶﾅ名称含)入力ﾁｪｯｸ
			if IsNull(agstrSyokuzaiData(2,aplngIdx)) or IsNull(agstrSyokuzaiData(3,aplngIdx)) or _
					agstrSyokuzaiData(2,aplngIdx) = "" or agstrSyokuzaiData(3,aplngIdx) = "" then 
				apstrColor = MASTER_TABLE_FIELD
				apstrHTML = "<input type=hidden name=chkKakunin><a href='javascript:asWinOpenChk(" & agstrSyokuzaiData(0,aplngIdx) & ",frmChgPage.hidSyokuzaiCd" & apstrText & ");'>入力</a></td>"
			else
				apstrColor = MASTER_TABLE_FIELD
				apstrHTML = "<input type=checkbox name=chkKakunin onclick='asSetKakunin(" & aplngIdx & ");'></td>"
				agintPhase = 1
			end if
		end if
		
		'単価ｱﾝﾏｯﾁ
		if agstrSyokuzaiData(28,aplngIdx) = "UNMATCH" then
			apstrColor = MASTER_TABLE_SUBFIELD
		end if
		
		%>
		<tr bgcolor=<% = apstrColor %> height="22px">
			<td align=center nowrap>
				<%=apstrHTML%>
			<td align=right nowrap>
			<%
			if IsNull(agstrSyokuzaiData(1,aplngIdx)) or agstrSyokuzaiData(1,aplngIdx)="" then%>
				<input type=text style="width:100%;height:95%" name="hidSyokuzaiCd" maxlength="13" onfocus="this.focus();"></td>
			<%
			else%>
				<input type=hidden name="hidSyokuzaiCd" value="<%=agstrSyokuzaiData(1,aplngIdx)%>"><a href="javascript:asWinOpenChk(<%=agstrSyokuzaiData(0,aplngIdx)%>,frmChgPage.hidSyokuzaiCd<%=apstrText%>);"><%=agstrSyokuzaiData(1,aplngIdx)%></a></td>
			<%
			end if%>
			<td align=left nowrap>
				<input type=hidden name="hidSyokuzaiNm">&nbsp;<a href="javascript:asWinOpenChk(<%=agstrSyokuzaiData(0,aplngIdx)%>,frmChgPage.hidSyokuzaiCd<%=apstrText%>);"><%=agstrSyokuzaiData(2,aplngIdx)%></a></td>
			<td align=left nowrap>
				<input type=hidden name="hidKakunin" value="0">
				<input type=hidden name="hidKikakuNm">&nbsp;<%=agstrSyokuzaiData(4,aplngIdx)%>
				<input type=hidden name="hidID" value="<%=agstrSyokuzaiData(0,aplngIdx)%>">
				<input type=hidden name="hidKigyoCd" value="<%=agstrSyokuzaiData(5,aplngIdx)%>">
				<input type=hidden name="hidSyokuzaiKana" value="<%=agstrSyokuzaiData(3,aplngIdx)%>">
			</td>
		</tr>
		<%
		aplngIdx = aplngIdx + 1
	Loop
	%>
	</table></form></div>
	</td>
	<%
	call asListHTML_right

end sub
%>
<%
Sub asListHTML_right()
'************************************************************************
'*  関数名　　: asListHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/12/13 Ver 002 区分変更  by 宮城
'************************************************************************
Dim aplngIdx	'ループカウンタ
Dim apstrHTML	'確認部HTML
Dim apstrColor	'bgcolor
Dim apstrShinkbn
Dim apstrGenkbn

	%>
	<!--明細-->
	<td height=100%>
	<div id="Layer_Right" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; left: 565px; top: 6px;">
	<table><tr height=25px><td></td></tr></table>
	<table width="2415px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<!--ﾍｯﾀﾞｰ部-->
	<tr height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="110px" nowrap><font color="white" nowrap>企業食材ｺｰﾄﾞ</font></td>
		<td width="280px" nowrap><font color="white" nowrap>企業食材名</font></td>
		<td width="250px" nowrap><font color="white" nowrap>企業名</font></td>
		<td width="80px" nowrap><font color="white" nowrap>取扱開始日</font></td>
		<td width="80px" nowrap><font color="white" nowrap>取扱終了日</font></td>
		<td width="50px" nowrap><font color="white" nowrap>企相場</font></td>
		<td width="50px" nowrap><font color="white" nowrap>業相場</font></td>
		<td width="100px" nowrap><font color="white" nowrap>業者本部単価</font></td>
		<td width="100px" nowrap><font color="white" nowrap>業者店舗単価</font></td>
		<td width="160px" nowrap><font color="white" nowrap>業者店舗単価適用区分</font></td>
		<td width="115px" nowrap><font color="white" nowrap>業者新単価開始日</font></td>
		<td width="100px" nowrap><font color="white" nowrap>業者新本部単価</font></td>
		<td width="100px" nowrap><font color="white" nowrap>業者新店舗単価</font></td>
		<td width="170px" nowrap><font color="white" nowrap>業者新店舗単価適用区分</font></td>
		<td width="100px" nowrap><font color="white" nowrap>本部単価</font></td>
		<td width="100px" nowrap><font color="white" nowrap>店舗単価</font></td>
		<td width="140px" nowrap><font color="white" nowrap>店舗単価適用区分</font></td>
		<td width="100px" nowrap><font color="white" nowrap>新単価開始日</font></td>
		<td width="100px" nowrap><font color="white" nowrap>新本部単価</font></td>
		<td width="100px" nowrap><font color="white" nowrap>新店舗単価</font></td>
		<td width="150px" nowrap><font color="white" nowrap>新店舗単価適用区分</font></td>
		<td nowrap><font color="white" nowrap>企単価単位</font></td>
		<td nowrap><font color="white" nowrap>業単価単位</font></td>
		<td nowrap><font color="white" nowrap>企発注単位</font></td>
		<td nowrap><font color="white" nowrap>業発注単位</font></td>
		<td nowrap><font color="white" nowrap>企業入数</font></td>
		<td nowrap><font color="white" nowrap>業者入数</font></td>
		<td nowrap><font color="white" nowrap>企業消費税</font></td>
		<td nowrap><font color="white" nowrap>業者消費税</font></td>
		<td nowrap><font color="white" nowrap>企発注区分</font></td>
		<td nowrap><font color="white" nowrap>業発注区分</font></td>
		<td nowrap><font color="white" nowrap>企業物流</font></td>
		<td nowrap><font color="white" nowrap>業者物流</font></td>
		<!--2002/03/29 みやぎ-->
		<td width="150px" nowrap><font color="white" nowrap>大分類名称</font></td>
		<td width="150px" nowrap><font color="white" nowrap>中分類名称</font></td>
	</tr>
	<%
	aplngIdx = 0
	Do until aplngIdx > ubound(agstrSyokuzaiData,2)
		
		'確認済みﾁｪｯｸ
		if agstrSyokuzaiData(29,aplngIdx)="済" and agstrSyokuzaiData(27,aplngIdx)="0" then 
			apstrColor = "Khaki"
		else
			apstrColor = MASTER_TABLE_FIELD
		end if

		'単価ｱﾝﾏｯﾁ
		if agstrSyokuzaiData(28,aplngIdx) = "UNMATCH" then
			apstrColor = MASTER_TABLE_SUBFIELD
		end if
		'相場品区分
		select case agstrSyokuzaiData(30,aplngIdx)
		case "相場品(通常)"
			apstrGenkbn = "通相"
		case "相場品"
			apstrGenkbn = "相場"
		case "通常品"
			apstrGenkbn = "通常"
		end select
		'業者相場品区分
		select case agstrSyokuzaiData(31,aplngIdx)
		case "相場品(通常)"
			apstrShinkbn = "通相"
		case "相場品"
			apstrShinkbn = "相場"
		case "通常品"
			apstrShinkbn = "通常"
		end select
		%>
		<tr bgcolor=<% = apstrColor %> height=22px>
			<!--企業食材CD-->
			<td align=right nowrap><% =agstrSyokuzaiData(7,aplngIdx)%></td>
			<!--2002/03/29 みやぎ-->
			<%IF CINT(agstrSyokuzaiData(41,aplngIdx)) = 0 THEN%>
			<!--企業食材名称-->
			<td align=left nowrap>&nbsp;<% =agstrSyokuzaiData(8,aplngIdx)%></td>
			<%ELSE%>
			<!--企業食材名称-->
			<td align=left nowrap>&nbsp;<FONT COLOR="RED"><% =agstrSyokuzaiData(8,aplngIdx)%></FONT></td>
			<%END IF%>
			<!--企業名称-->
			<td align=left nowrap>&nbsp;<% =agstrSyokuzaiData(6,aplngIdx)%></td>
			<!--取扱開始日-->
			<td align=left nowrap>&nbsp;<% =asResetDate(agstrSyokuzaiData(9,aplngIdx))%></td>
			<!--取扱終了日-->
			<td align=left nowrap>&nbsp;<% =asResetDate(agstrSyokuzaiData(10,aplngIdx))%></td>
			<!--諸口･相場品区分-->
			<%if agstrSyokuzaiData(30,aplngIdx) = agstrSyokuzaiData(31,aplngIdx) then%>	
				<td align=left colspan=2 nowrap><% =cfSetSpace(agstrSyokuzaiData(31,aplngIdx))%></td>
			<%else
				if agstrSyokuzaiData(27,aplngIdx) = "0"  then %>
					<td align=left nowrap><% =apstrGenkbn%></td>
					<td align=left nowrap><% =apstrShinkbn%></td>
				<%else%>
						<td align=left nowrap><% =apstrGenkbn%></td>
						<td align=left nowrap><% =apstrShinkbn%></td>
				<%end if%>
			<%end if%>
			<!--業者本部旧売価-->
			<td align=right nowrap><% =formatnumber(agstrSyokuzaiData(11,aplngIdx),2)%></td>
			<!--業者店舗旧売価-->
			<td align=right nowrap>
			<%= Formatnumber(afCalcTanka_HTML(agstrSyokuzaiData(11,aplngIdx),agstrSyokuzaiData(12,aplngIdx),agstrSyokuzaiData(44,aplngIdx)))%>
			</td>
			<!-- 業者店舗旧売価適用区分 -->
		<%	Call asCreateTekiyouKbn_HTML(agstrSyokuzaiData(12,aplngIdx),agstrSyokuzaiData(44,aplngIdx)) %>
			<!--業者新単価開始日-->
			<td align=left nowrap>&nbsp;<% =asResetDate(agstrSyokuzaiData(13,aplngIdx))%></td>
			<%if agstrSyokuzaiData(13,aplngIdx) = "9999/99/99" or agstrSyokuzaiData(13,aplngIdx) = "" then%>
			<!--業者本部新売価-->
			<td align=right nowrap>　</td>
			<!--業者店舗新売価-->
			<td align=right nowrap>　</td>
			<!-- 業者店舗新売価適用区分 -->
			<td align="right" nowrap>&nbsp;</td>
			<%else%>
			<!--業者本部新売価-->
			<td align=right nowrap><% =formatnumber(agstrSyokuzaiData(14,aplngIdx),2)%></td>
			<!--業者店舗新売価-->
			<td align=right nowrap>
			<%= Formatnumber(afCalcTanka_HTML(agstrSyokuzaiData(14,aplngIdx),agstrSyokuzaiData(15,aplngIdx),agstrSyokuzaiData(45,aplngIdx)))%>
			</td>
			<!-- 業者店舗新売価適用区分 -->
		<%	Call asCreateTekiyouKbn_HTML(agstrSyokuzaiData(15,aplngIdx),agstrSyokuzaiData(45,aplngIdx)) %>
			<%end if%>
			<!--本部旧売価-->
			<td align=right nowrap><% =formatnumber(agstrSyokuzaiData(16,aplngIdx),2)%></td>
			<!--店舗旧売価-->
			<td align=right nowrap>
			<%= Formatnumber(afCalcTanka_HTML(agstrSyokuzaiData(16,aplngIdx),agstrSyokuzaiData(17,aplngIdx),agstrSyokuzaiData(46,aplngIdx)))%>
			</td>
			<!-- 業者店舗新売価適用区分 -->
		<%	Call asCreateTekiyouKbn_HTML(agstrSyokuzaiData(17,aplngIdx),agstrSyokuzaiData(46,aplngIdx)) %>
			<!--新単価開始日-->
			<td align=left nowrap>&nbsp;<% =asResetDate(agstrSyokuzaiData(18,aplngIdx))%></td>
			<%if agstrSyokuzaiData(18,aplngIdx) = "9999/99/99" or agstrSyokuzaiData(18,aplngIdx) = "" then%>
			<!--本部新売価-->
			<td align=right nowrap>　</td>
			<!--店舗新売価-->
			<td align=right nowrap>　</td>
			<!-- 業者店舗新売価適用区分 -->
			<td align="right" nowrap>&nbsp;</td>
			<%else%>
			<!--本部新売価-->
			<td align=right nowrap><% =formatnumber(agstrSyokuzaiData(19,aplngIdx),2)%></td>
			<!--店舗新売価-->
			<td align=right nowrap>
			<%= Formatnumber(afCalcTanka_HTML(agstrSyokuzaiData(19,aplngIdx),agstrSyokuzaiData(20,aplngIdx),agstrSyokuzaiData(47,aplngIdx)))%>
			</td>
			<!-- 業者店舗新売価適用区分 -->
		<%	Call asCreateTekiyouKbn_HTML(agstrSyokuzaiData(20,aplngIdx),agstrSyokuzaiData(47,aplngIdx)) %>
			<%end if%>
			<!--単価単位-->

			<%if agstrSyokuzaiData(21,aplngIdx) = agstrSyokuzaiData(32,aplngIdx) then%>	
				<td align=center colspan=2 nowrap><% =agstrSyokuzaiData(21,aplngIdx)%></td>
			<%else %>
				<td align=center nowrap><% =agstrSyokuzaiData(32,aplngIdx)%></td>
				<td align=center nowrap><% =agstrSyokuzaiData(21,aplngIdx)%></td>
			<%end if%>
			
			<!--発注単位-->
			<%if agstrSyokuzaiData(22,aplngIdx) = agstrSyokuzaiData(33,aplngIdx) then%>	
				<td align=center colspan=2 nowrap><% =agstrSyokuzaiData(22,aplngIdx)%></td>
			<%else %>
				<td align=center nowrap><% =agstrSyokuzaiData(33,aplngIdx)%></td>
				<td align=center nowrap><% =agstrSyokuzaiData(22,aplngIdx)%></td>
			<%end if%>

			<!--発注入数-->
			<%if CSTR(agstrSyokuzaiData(23,aplngIdx)) = CSTR(agstrSyokuzaiData(35,aplngIdx)) then%>	
				<td align=right colspan=2 nowrap><% =formatnumber(agstrSyokuzaiData(23,aplngIdx),3)%></td>
			<%else %>
				<td align=right nowrap><% =formatnumber(agstrSyokuzaiData(35,aplngIdx),3)%></td>
				<td align=right nowrap><% =formatnumber(agstrSyokuzaiData(23,aplngIdx),3)%></td>
			<%end if%>

			<!--消費税区分-->

			<%if CSTR(agstrSyokuzaiData(24,aplngIdx)) = CSTR(agstrSyokuzaiData(36,aplngIdx)) then%>	
			<%
				select case agstrSyokuzaiData(36,aplngIdx)
				case "0"
					agstrSyokuzaiData(36,aplngIdx)="外税"
				case "1"
					agstrSyokuzaiData(36,aplngIdx)="内税"
				case "2"
					agstrSyokuzaiData(36,aplngIdx)="非課税"
				end select
			%>	

				<td align=center colspan=2 nowrap><% =agstrSyokuzaiData(36,aplngIdx)%></td>
			<%else %>
			<%
				select case agstrSyokuzaiData(36,aplngIdx)
				case "0"
					agstrSyokuzaiData(36,aplngIdx)="外税"
				case "1"
					agstrSyokuzaiData(36,aplngIdx)="内税"
				case "2"
					agstrSyokuzaiData(36,aplngIdx)="非課税"
				end select
			%>	
				<td align=center nowrap><% =agstrSyokuzaiData(36,aplngIdx)%></td>
			<%
				select case agstrSyokuzaiData(24,aplngIdx)
				case "0"
					agstrSyokuzaiData(24,aplngIdx)="外税"
				case "1"
					agstrSyokuzaiData(24,aplngIdx)="内税"
				case "2"
					agstrSyokuzaiData(24,aplngIdx)="非課税"
				end select
			%>	

				<td align=center nowrap><% =agstrSyokuzaiData(24,aplngIdx)%></td>
			<%end if%>



			<!--発注区分-->

			<%if CSTR(agstrSyokuzaiData(25,aplngIdx)) = CSTR(agstrSyokuzaiData(37,aplngIdx)) then%>	
			<%
				if agstrSyokuzaiData(25,aplngIdx)="0" then
					agstrSyokuzaiData(25,aplngIdx)="通常"
				else
					agstrSyokuzaiData(25,aplngIdx)="二次店発注"
				end if
			%>

				<td align=center colspan=2 nowrap>&nbsp;<% =agstrSyokuzaiData(25,aplngIdx)%></td>
			<%else %>
			<%
				if agstrSyokuzaiData(37,aplngIdx)="0" then
					agstrSyokuzaiData(37,aplngIdx)="通常"
				else
					agstrSyokuzaiData(37,aplngIdx)="二次店発注"
				end if
			%>
				<td align=center nowrap><% =agstrSyokuzaiData(37,aplngIdx)%></td>
			<%
				if agstrSyokuzaiData(25,aplngIdx)="0" then
					agstrSyokuzaiData(25,aplngIdx)="通常"
				else
					agstrSyokuzaiData(25,aplngIdx)="二次店発注"
				end if
			%>

				<td align=center nowrap><% =agstrSyokuzaiData(25,aplngIdx)%></td>
			<%end if%>



			<!--物流区分-->
			<%if CSTR(agstrSyokuzaiData(26,aplngIdx)) = CSTR(agstrSyokuzaiData(38,aplngIdx)) then%>	
			<%
				select case agstrSyokuzaiData(26,aplngIdx)
				case "0"
					agstrSyokuzaiData(26,aplngIdx)="直送"
				case "1"
					agstrSyokuzaiData(26,aplngIdx)="一括物流"
				case "2"
					agstrSyokuzaiData(26,aplngIdx)="共同配送"
				end select
			%>	
				<td align=CENTER colspan=2 nowrap>&nbsp;<% =agstrSyokuzaiData(26,aplngIdx)%></td>
			<%else %>
			<%
				select case agstrSyokuzaiData(38,aplngIdx)
				case "0"
					agstrSyokuzaiData(38,aplngIdx)="直送"
				case "1"
					agstrSyokuzaiData(38,aplngIdx)="一括物流"
				case "2"
					agstrSyokuzaiData(38,aplngIdx)="共同配送"
				end select
			%>	
				<td align=CENTER nowrap>&nbsp;<% =agstrSyokuzaiData(38,aplngIdx)%></td>

			<%
				select case agstrSyokuzaiData(26,aplngIdx)
				case "0"
					agstrSyokuzaiData(26,aplngIdx)="直送"
				case "1"
					agstrSyokuzaiData(26,aplngIdx)="一括物流"
				case "2"
					agstrSyokuzaiData(26,aplngIdx)="共同配送"
				end select
			%>	
				<td align=CENTER nowrap>&nbsp;<% =agstrSyokuzaiData(26,aplngIdx)%></td>
			<%end if%>
			
			<!--2002/03/29 みやぎ-->
			<%IF CINT(agstrSyokuzaiData(42,aplngIdx)) = 0 THEN%>
			<!--大分類-->
			<td align=left nowrap>&nbsp;<% =agstrSyokuzaiData(39,aplngIdx)%></td>
			<%ELSE%>
			<!--大分類-->
			<td align=left nowrap>&nbsp;<FONT COLOR="RED"><% =agstrSyokuzaiData(39,aplngIdx)%></FONT></td>
			<%END IF%>
			<%IF CINT(agstrSyokuzaiData(43,aplngIdx)) = 0 THEN%>
			<!--中分類-->
			<td align=left nowrap>&nbsp;<% =agstrSyokuzaiData(40,aplngIdx)%></td>
			<%ELSE%>
			<!--中分類-->
			<td align=left nowrap>&nbsp;<FONT COLOR="RED"><% =agstrSyokuzaiData(40,aplngIdx)%></FONT></td>
			<%END IF%>
	<%
		aplngIdx = aplngIdx + 1
	Loop
	%>
	</table></div>
	</td></tr></table>
	<%
end sub
%>

<%
function asResetDate(apstrDate)
'************************************************************************
'*  関数名　　: asResetDate 
'*  版数　　　: 001
'*  機能概要　: 日付の再セット(9999/99/99)は削除
'*  引数　　　: apstrDate 日付
'*  戻り値　　: 無し
'*  備考　　　: 9999/99/99の非表示対策
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 山村
'************************************************************************
	if apstrDate="9999/99/99" then
		asResetDate = ""
	else
		asResetDate = apstrDate
	end if
end function

Sub asSet_Where
'************************************************************************
'*  関数名　　: asSet_Where 
'*  版数　　　: 001
'*  機能概要　: 検索条件文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
	if agselectKigyoCd = "NOSELECT" then
		agstrWhere = " 業者CD = " & aglngKigyoCd & " " 
	else
		agstrWhere = " 業者CD = " & aglngKigyoCd & " AND 企業CD IN (" & agselectKigyoCd & ") "
	end if
	
	agstrWhere = agstrWhere + "AND ((企業反映日付 IS NOT NULL AND 企業反映日付 >= '" & agstrDate & "') OR ((CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) >= '" & agstrDate & "' OR 登録日付 IS NULL)) " 
	
	if agintUnMatch="on" then
		agstrWhere = agstrWhere & "AND (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価) "
	end if
	if agblnNoCd="on" then
		agstrWhere = agstrWhere & "AND (業者食材CD IS NULL OR 業者食材CD='') "
	end if
	if not(agblnNosyonin="on" and agblnSyonin="on") then
		if agblnNosyonin="on" then
			agstrWhere = agstrWhere & "AND (企業反映日付 < (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) OR 企業反映日付 IS NULL) "
		end if
		if agblnSyonin="on" then 
			agstrWhere = agstrWhere & "AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) OR 登録日付 IS NULL) "
		end if
	end if
	if agblnNoChk="on" then
		agstrWhere = agstrWhere & "AND 企業更新ﾌﾗｸﾞ = 1 "
	end if
end sub

Sub	asSet_DownLoadFile
'************************************************************************
'*  関数名　　: asSet_DownLoadFile 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrResultFlg
Dim aplngCnt
Dim apstrField()
Dim apstrDowloadKey
Dim apIdx
Dim apstrView 	
Dim agintResultFlg

	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= 'VM_業者食材一覧' " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aplngCnt,apstrField,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE	
		call asDisplayMsg(1)		'データ無し処理
	case SQL_DATA_DEL	
		call asDisplayMsg(2)		'他ユーザからのデータ削除時の処理
	case SQL_NG			
		call asDisplayMsg(99)		'DBエラー時の処理
	case else
		apstrDowloadKey=""
		for apIdx=0 to ubound(apstrField,2)
			select case apstrField(0,apIdx)
			'ダウンロードしない項目　'2002/02/06 企業反映日付,企業更新ﾌﾗｸﾞ追加
			case "","修正日付","登録日付","食材ID","企業反映日付","企業更新ﾌﾗｸﾞ"
			'ダウンロード項目の設定
			case else
				if cint(apIdx)=1 then
					apstrDowloadKey = apstrField(1,apIdx)
				else
					apstrDowloadKey = apstrDowloadKey & "," & apstrField(1,apIdx)
				end if
			end select
		next
		'ダウンロード
		call asSet_Where	'検索条件作成
		agstrWhere = " AND " & agstrWhere & " AND (Not 業者食材CD IS Null AND 業者食材CD<>'')"
		
		select case cfDownLoadSQL2("VM_業者食材一覧",apstrDowloadKey,"業者CD",agstrWhere,"M_Gsyokuzai",true)
		case SQL_NG	'ﾃﾞｰﾀ取得失敗
			call asDisplayMsg(99)
		case SQL_DATA_NONE	
			call asDisplayMsg(1)		'データ無し処理
		case SQL_DATA_DEL	
			call asDisplayMsg(2)		'他ユーザからのデータ削除時の処理
		end select		
		
	end select
end sub


'**未使用  2001/12/14	miyagi
Sub	asSet_DownLoadFileXXXXX
'************************************************************************
'*  関数名　　: asSet_DownLoadFile** 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrWhere			'検索条件
Dim apstrHeadder(1,34)	'ﾍｯﾀﾞｰ情報

	'ﾍｯﾀﾞｰ情報
	apstrHeadder(0, 0)="食材ID"
	apstrHeadder(0, 1)="業者食材CD"
	apstrHeadder(0, 2)="業者食材名称"
	apstrHeadder(0, 3)="業者食材ｶﾅ名称"
	apstrHeadder(0, 4)="規格"
	apstrHeadder(0, 5)="規格ｶﾅ名称"
	apstrHeadder(0, 6)="企業CD"
	apstrHeadder(0, 7)="企業略称"
	apstrHeadder(0, 8)="企業食材CD"
	apstrHeadder(0, 9)="企業食材名称"
	apstrHeadder(0,10)="企業食材ｶﾅ名称"
	apstrHeadder(0,11)="取扱開始日"
	apstrHeadder(0,12)="取扱終了日"
	apstrHeadder(0,13)="業者本部旧売価"
	apstrHeadder(0,14)="業者店舗旧売価"
	apstrHeadder(0,15)="業者新単価開始日"
	apstrHeadder(0,16)="業者本部新売価"
	apstrHeadder(0,17)="業者店舗新売価"
	apstrHeadder(0,18)="本部旧売価"
	apstrHeadder(0,19)="店舗旧売価"
	apstrHeadder(0,20)="新単価開始日"
	apstrHeadder(0,21)="本部新売価"
	apstrHeadder(0,22)="店舗新売価"
	apstrHeadder(0,23)="単価単位"
	apstrHeadder(0,24)="単価単位名称"
	apstrHeadder(0,25)="発注単位"
	apstrHeadder(0,26)="発注単位名称"
	apstrHeadder(0,27)="発注入数"
	apstrHeadder(0,28)="消費税区分"
	apstrHeadder(0,29)="消費税区分(名称)"
	apstrHeadder(0,30)="発注区分"
	apstrHeadder(0,31)="発注区分(名称)"
	apstrHeadder(0,32)="物流区分"
	apstrHeadder(0,33)="物流区分(名称)"
	apstrHeadder(0,34)="業者CD"
	'文字ﾌﾗｸﾞ
	apstrHeadder(1, 0)="1"
	apstrHeadder(1, 1)="0"
	apstrHeadder(1, 2)="0"
	apstrHeadder(1, 3)="0"
	apstrHeadder(1, 4)="0"
	apstrHeadder(1, 5)="0"
	apstrHeadder(1, 6)="1"
	apstrHeadder(1, 7)="0"
	apstrHeadder(1, 8)="0"
	apstrHeadder(1, 9)="0"
	apstrHeadder(1,10)="0"
	apstrHeadder(1,11)="0"
	apstrHeadder(1,12)="0"
	apstrHeadder(1,13)="1"
	apstrHeadder(1,14)="1"
	apstrHeadder(1,15)="0"
	apstrHeadder(1,16)="1"
	apstrHeadder(1,17)="1"
	apstrHeadder(1,18)="1"
	apstrHeadder(1,19)="1"
	apstrHeadder(1,20)="0"
	apstrHeadder(1,21)="1"
	apstrHeadder(1,22)="1"
	apstrHeadder(1,23)="1"
	apstrHeadder(1,24)="0"
	apstrHeadder(1,25)="1"
	apstrHeadder(1,26)="0"
	apstrHeadder(1,27)="1"
	apstrHeadder(1,28)="1"
	apstrHeadder(1,29)="0"
	apstrHeadder(1,30)="1"
	apstrHeadder(1,31)="0"
	apstrHeadder(1,32)="1"
	apstrHeadder(1,33)="0"
	apstrHeadder(1,34)="1"

	'WHERE文作成
	if agselectKigyoCd = "NOSELECT" then
		apstrWhere = "WHERE 業者CD = " & aglngKigyoCd & " " 
	else
		apstrWhere = "WHERE 業者CD = " & aglngKigyoCd & " AND M_業者企業食材.企業CD IN (" & agselectKigyoCd & ") "
	end if
	
	apstrWhere = apstrWhere + "AND ((CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) >= '" & agstrDate & "' OR 登録日付 IS NULL) " 
	
	if agintUnMatch="on" then
		apstrWhere = apstrWhere & "AND (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価) "
	end if
	if agblnNoCd="on" then
		apstrWhere = apstrWhere & "AND (業者食材CD IS NULL OR 業者食材CD='') "
	end if
	if not(agblnNosyonin="on" and agblnSyonin="on") then
		if agblnNosyonin="on" then
			apstrWhere = apstrWhere & "AND (企業反映日付 < (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) OR 企業反映日付 IS NULL) "
		end if
		if agblnSyonin="on" then 
			apstrWhere = apstrWhere & "AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) OR 登録日付 IS NULL) "
		end if
	end if
	if agblnNoChk="on" then
		apstrWhere = apstrWhere & "AND 企業更新ﾌﾗｸﾞ = 1 "
	end if
	
	'SQL作成
	xStr = "SELECT 食材ID,業者食材CD,業者食材名称,業者食材ｶﾅ名称,規格,規格ｶﾅ名称," & _
		   "       M_業者企業食材.企業CD,企業略称,企業食材CD,企業食材名称,企業食材ｶﾅ名称," & _
		   "       取扱開始日,取扱終了日,業者本部旧売価,業者店舗旧売価," & _
		   "       業者新単価開始日,業者本部新売価,業者店舗新売価," & _
		   "       本部旧売価,店舗旧売価,新単価開始日,本部新売価,店舗新売価," & _
		   "       単価単位,M_単価単位.単位名称,発注単位,M_発注単位.単位名称,発注入数," & _
		   "       M_業者企業食材.消費税区分,CASE WHEN M_業者企業食材.消費税区分=0 THEN '外税' ELSE CASE WHEN M_業者企業食材.消費税区分=1 THEN '内税' ELSE '非課税' END END," & _
		   "       M_業者企業食材.発注区分,CASE WHEN M_業者企業食材.発注区分=0 THEN '通常' ELSE '二次店発注' END," & _
		   "       物流区分,CASE WHEN 物流区分=0 THEN '直送' ELSE CASE WHEN 物流区分=1 THEN '一括物流' ELSE '共同配送' END END," & _
		   "       M_業者企業食材.業者CD " 
	xStr = xStr & "FROM ((((M_業者企業食材 LEFT JOIN M_企業 ON M_業者企業食材.企業CD=M_企業.企業CD) " & _
				  "LEFT JOIN M_仕入先 AS M_二次店 ON M_二次店.仕入先CD=M_業者企業食材.二次店仕入先CD) " & _
				  "LEFT JOIN M_仕入先 AS M_新二次店 ON M_新二次店.仕入先CD=M_業者企業食材.新二次店仕入先CD) " & _ 
				  "LEFT JOIN M_単位 AS M_単価単位 ON M_単価単位.単位CD=M_業者企業食材.単価単位) " & _
				  "LEFT JOIN M_単位 AS M_発注単位 ON M_発注単位.単位CD=M_業者企業食材.発注単位 " 
	xStr = xStr & apstrWhere 
	xStr = xStr & "ORDER BY M_業者企業食材.企業CD,業者食材CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngSyokuzaiCnt,agstrSyokuzaiData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE	
		call asDisplayMsg(1)		'データ無し処理
	case SQL_DATA_DEL	
		call asDisplayMsg(2)		'他ユーザからのデータ削除時の処理
	case SQL_NG			
		call asDisplayMsg(99)		'DBエラー時の処理
	case else			
		call csDownLoad(apstrHeadder,agstrSyokuzaiData,"M_Gsyokuzai",true,true)				
	end select
end sub
%>
 
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
Dim apintIdx

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください"
	case 3
		apstrMsg = "以下のデータが重複します<br>再度食材コードを入力してください<br><br>"
	case 4
		apstrMsg = "コントロールマスタが正しく設定されていません"
	case 9
		apstrMsg = "更新が終了しました"
	case 10
		apstrMsg = "更新データがありませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="frmCommand.submit();">
	<table width=100% height=100%>
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
<%	if apintMsgCd = 3 then
		apintIdx=0
		Do until apintIdx > aglngChofukuCnt - 1%>
			<font color="red">業者食材CD=「<%=agstrChofukuData(1,apintIdx)%>」、企業CD=「<%=agstrChofukuData(2,apintIdx)%>」</font><br>
<%			
			apintIdx=apintIdx+1
		loop
	end if
%>	
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>


<%
function afIkkatuKakunin()
'************************************************************************
'*  関数名　　: function afIkkatuKakunin() 
'*  版数　　　: 001
'*  機能概要　: 一括確認
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/31 Ver 001 版数を001とする  by 志藤
'*            : 2005/08/18 Rev5.8.17 更新クエリを書き直し by 安倍
'************************************************************************
Dim apintErrcd
Dim xCnt

	afIkkatuKakunin = false
	
on error resume next

	'データベース接続
	if not(cfConnectDatabase) then exit function 

	objConn.BeginTrans

'Rev 1.5.2 2002/03/28 分類,食材名称を無条件に企業食材→業者食材にするように修正
	
	xStr = "UPDATE M_業者企業食材 "
	xStr = xStr & " SET 企業更新ﾌﾗｸﾞ = 0, "
	xStr = xStr & " 業者新単価開始日 = M_業者企業食材.新単価開始日, "
	xStr = xStr & " 業者本部旧売価 = M_業者企業食材.本部旧売価, "
	xStr = xStr & " 業者本部新売価 = M_業者企業食材.本部新売価, "
	xStr = xStr & " 業者店舗旧売価 = M_業者企業食材.店舗旧売価, "
	xStr = xStr & " 業者店舗新売価 = M_業者企業食材.店舗新売価, "
	xStr = xStr & " 業者店舗旧単価適用区分 = M_業者企業食材.店舗旧単価適用区分, "
	xStr = xStr & " 業者店舗新単価適用区分 = M_業者企業食材.店舗新単価適用区分, "
	xStr = xStr & " 業者単価単位 = M_業者企業食材.単価単位, "
	xStr = xStr & " 業者発注入数 = M_業者企業食材.発注入数, "
	xStr = xStr & " 業者発注単位 = M_業者企業食材.発注単位, "
	xStr = xStr & " 業者消費税区分 = M_業者企業食材.消費税区分, "
	xStr = xStr & " 業者発注区分 = M_業者企業食材.発注区分, "
	xStr = xStr & " 業者物流区分 = M_業者企業食材.物流区分, "
	xStr = xStr & " 大分類CD = CASE WHEN M_企業食材.大分類CD IS NULL OR 業者委任ﾌﾗｸﾞ = 0 OR 業者委任ﾌﾗｸﾞ IS NULL THEN "
	xStr = xStr & " M_業者企業食材.大分類CD ELSE M_企業食材.大分類CD END, "
	xStr = xStr & " 中分類CD = CASE WHEN M_企業食材.中分類CD IS NULL OR 業者委任ﾌﾗｸﾞ = 0 OR 業者委任ﾌﾗｸﾞ IS NULL THEN "
	xStr = xStr & " M_業者企業食材.中分類CD ELSE M_企業食材.中分類CD END, "
	xStr = xStr & " 企業食材名称 = CASE WHEN M_企業食材.企業食材名称 IS NULL OR 業者委任ﾌﾗｸﾞ = 0 THEN "
	xStr = xStr & " M_業者企業食材.企業食材名称 ELSE M_企業食材.企業食材名称 END, "
	xStr = xStr & " 企業食材ｶﾅ名称 = CASE WHEN M_企業食材.企業食材ｶﾅ名称 IS NULL OR 業者委任ﾌﾗｸﾞ = 0 THEN "
	xStr = xStr & " M_業者企業食材.企業食材ｶﾅ名称 ELSE M_企業食材.企業食材ｶﾅ名称 END, "
	xStr = xStr & " 業者新二次店開始日 = M_業者企業食材.新二次店開始日, "
	xStr = xStr & " 業者二次店仕入先CD = M_業者企業食材.二次店仕入先CD, "
	xStr = xStr & " 業者新二次店仕入先CD = M_業者企業食材.新二次店仕入先CD, "
	xStr = xStr & " 登録日付 = (CASE WHEN 登録日付 IS NULL THEN 企業反映日付 ELSE 登録日付 END), "
	xStr = xStr & " 修正日付 = (CASE WHEN 登録日付 IS NULL THEN NULL ELSE 企業反映日付 END), "
	xStr = xStr & " 登録ﾕｰｻﾞID = (CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 登録ﾕｰｻﾞID END), "
	xStr = xStr & " 修正ﾕｰｻﾞID = (CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN NULL ELSE '" & Session("LogonID") & "' END),"
	'2011/3/1 対応漏れ分追加
	xStr = xStr & " 業者取扱開始日=取扱開始日,"
	xStr = xStr & " 業者取扱終了日=取扱終了日"
	
	xStr = xStr & " FROM M_業者企業食材 "
	xStr = xStr & " LEFT JOIN M_企業食材 ON M_業者企業食材.企業CD = M_企業食材.企業CD AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
	xStr = xStr & " LEFT JOIN VM_企業仕入先 ON M_業者企業食材.企業CD = VM_企業仕入先.企業CD AND M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD "
	xStr = xStr & " WHERE 業者CD = " & aglngKigyoCd & " AND 企業更新ﾌﾗｸﾞ = 1 AND "
	xStr = xStr & " (業者食材CD <> '' AND 業者食材CD IS NOT NULL) AND "
	xStr = xStr & " (業者食材名称 <> '' AND 業者食材名称 IS NOT NULL) AND "
	xStr = xStr & " (業者食材ｶﾅ名称 <> '' AND 業者食材ｶﾅ名称 IS NOT NULL) "
	xStr = xStr & " AND 業者相場品区分 = 相場品区分"
	
	objConn.Execute xStr,xCnt
			
	apintErrcd = ERR.NUMBER
	If apintErrcd = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(1,xStr,1,apintErrcd,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(1,xStr,0,apintErrcd,ERR.DESCRIPTION,FALSE)
	End If
	
	if apintErrcd<>0 then
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	else
		objConn.CommitTrans
		afIkkatuKakunin=true
	end if
	
	call cfCloseDatabase
	
	if xCnt=0 then
		call asDisplayMsg(10)
	else
		call asDisplayMsg(9)
	end if
end function	
%>

<%
Function afCalcTanka_HTML(apHTanka,apTTanka,apKbn)
'************************************************************************
'*  関数名　　: Function afCalcTanka_HTML() 
'*  版数　　　: 001
'*  機能概要　: 単価HTMLを作成
'*  引数　　　: apHTanka:	本部単価
'*            : apTTanka:	店舗単価
'*            : apKbn   :	単価適用区分
'*  戻り値　　: 計算された単価
'*  備考　　　:
'*  更新履歴　: 2005/08/17 Rev5.8.17 版数を001とする by 安倍
'************************************************************************
	afCalcTanka_HTML = 0

	' 単価適用区分が"UP率"であるならば
	If apKbn = "0" Then
		' "UP率"に0が設定されているならば
		If apTTanka = 0 Then
			' 店舗単価に本部単価の値をそのまま設定
			afCalcTanka_HTML = apHTanka
		Else
			afCalcTanka_HTML = apHTanka + (apHTanka * (apTTanka / 100))
		End If
	' 単価適用区分が"UP金額"であるならば
	ElseIf apKbn = "1" Then
		afCalcTanka_HTML = apHTanka + apTTanka
	' 単価適用区分が"固定金額"であるならば
	Else
		afCalcTanka_HTML = apTTanka
	End If
End Function
%>

<%
Sub asCreateTekiyouKbn_HTML(apTanka,apKbn)
'************************************************************************
'*  関数名　　: Sun asCreateTekiyouKbn_HTML() 
'*  版数　　　: 001
'*  機能概要　: 単価適用区分HTMLを作成
'*  引数　　　: apTanka:	単価
'*            : apKbn  :	単価適用区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/17 Rev5.8.17 版数を001とする by 安倍
'************************************************************************
%>
	<td align="right" nowrap>
		<%=Formatnumber(apTanka,2)%>
<%	' 単価適用区分が"UP率"ならば
	If apKbn = "0" Then
%>		(UP率(%))
<%	' 単価適用区分が"UP金額"ならば
	ElseIf apKbn = "1" Then
%>		(UP金額)
<%	' 単価適用区分が"固定金額"ならば
	Else
%>		(固定金額)
<%	End If
%>	</td>
<%
End Sub
%>
