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
'*  ファイル名　　: syokuzaiset.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 食材選択画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/20 Ver 001 版数を001とする  by 林田
'*  　　　　　　　: 2001/04/09 Ver 002 レシピ設定画面がページ設定可になったことによる変更	by 林田
'*  　　　　　　　: 2005/01/21 Ver 003 検索条件追加 By:Motono
'*  　　　　　　　: 2005/06/02 Ver 004 項目追加(発注制御区分)  by toho大森
'*          　　  : 2014/10/17 Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'************************************************************************
Dim apintRcdNum				'レコードナンバー
Dim aplngSyokuzaiCnt		'検索データ総数
Dim apstrSyokuzaiData()		'検索結果データ
Dim apblnResult				'検索結果フラグ
Dim apintHyoujiKensu		'検索結果の1ページ表示件数
Dim apintKensakuHoukou		'検索方向
Dim aplngKigyo				'企業コード
Dim aplngGyotaiCd
Dim aplngTenpoCd
Dim aplngMenu				'メニューコード
Dim aplngDaibunrui			'大分類格納用
Dim aplngTyubunrui			'中分類格納用
Dim apintSeihinKBN			'半製品区分
Dim apstrSql				'SQL文字列
Dim apstrSessionID			'セッションID
Dim apstrSakuseiYMD			'作成日付
Dim	apintSyokuCDFrom		'食材コード開始
Dim	apintSyokuCDTo			'食材コード終了
Dim	apintSyokuName			'食材名称
Dim	apintBSyokuCDFrom		'基本食材コード開始
Dim	apintBSyokuCDTo			'基本食材コード終了
Dim	apintBSyokuName			'基本食材名称
Dim apstrDate
Dim apintOpenPhase
Dim xOnclick			
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= MASTER_STYLESHEET%>">
</head>

<SCRIPT Language="JavaScript">
<!--

history.forward(); //ブラウザの戻るボタンを無効化

function CommandRedrawOK(){
<% if Request("hidOpenPhase")="" then %>
	parent.fraCommand.imgJikko.src="../images/sentakujikko.gif";
	parent.fraCommand.imgJikko.disabled=false;
<% end if	%>
}
function CommandRedrawNone(){
<% if Request("hidOpenPhase")="" then %>
	parent.fraCommand.imgJikko.src="../images/sentakujikko_disable.gif";
	parent.fraCommand.imgJikko.disabled=true;
<% end if	%>
}
function MovePage(xNum)
{
	frmSyokuzai.hidKensakuHoukou.value=1;
	frmSyokuzai.hidRcdNumber.value=frmSyokuzai.selHyoujiKensuList.value * (xNum - 2);
	frmSyokuzai.submit();
}

//-->
</script>

<%
	'セッションチェック
	if cfSessionChk then 
		'DB接続
		if (cfConnectDatabase) then
			'メイン
			call asMain
			'DB接続解除
			call cfCloseDatabase
		else 
			call asErrorHTML(98)
		end if
	end if
	
sub asMain()


	'変数にセット
	call asDataSet

	Select Case Request("hidKousinPhase")
	case "0"
		'WKファイル更新
		if Not(afUpdWk) then exit sub
		'WKファイル取得
		if Not(afGetWk) then exit sub
		call asEditHTML
	Case "1"
		'WKファイル更新
		if Not(afUpdWk) then exit sub
		call asSubmit
	Case Else
		'WKファイル削除
		if Not(afDelWK) then exit sub
		'WKファイル作成
		if Not(afCreateWk) then exit sub
		'WKファイル取得
		if Not(afGetWk) then exit sub
		call asEditHTML
	End Select

End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/20 Ver 001 版数を001とする  by 林田
'*          　: 2005/01/21 Ver 002 検索条件追加 By:Motono
'************************************************************************
	'変数にセット

	'表示件数
	apintHyoujiKensu = Request("selHyoujiKensuList")
	
	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		apintKensakuHoukou = 0
	else
		apintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")
	
	'企業コード
	aplngKigyo = Session("wk_ComCD")
	'業態コード
	aplngGyotaiCd = Request("selGyotaiList")
	'店舗コード
	aplngTenpoCd = Request("selTenpoList")
	'SESSION
	apstrSessionID = session.SessionID
	
	'大分類コード
	aplngDaibunrui = Request("selDaibunruiList")
	
	'中分類コード
	aplngTyubunrui = Request("selTyubunruiList")

	'作成日付
	apstrSakuseiYMD = Request("hidWkTime")
	
	apintSyokuCDFrom = Request("txtFrom")
	apintSyokuCDTo = Request("txtTo")
	apintSyokuName = Request("txtName")
	apintBSyokuCDFrom = Request("txtBFrom")
	apintBSyokuCDTo = Request("txtBTo")
	apintBSyokuName = Request("txtBName")
	
	apintOpenPhase = Request("hidOpenPhase")
	
	apstrDate = Request("hidYoyaku")
	if apstrDate="" then
		apstrDate=Format(now,"yyyy/mm/dd")
	end if

End sub
%>

<%
function afCreateWk()
'************************************************************************
'*  関数名　　: afCreateWk() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2005/01/21 Ver 002 検索条件追加 By:Motono
'*  　　　　　: 2006/07/14 Ver 003 条件変更によるSQL見直し 山村
'*          　: 2014/10/17 Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'************************************************************************
Dim xSql
Dim xIdx
Dim xKSyokuzai()
Dim xCnt
Dim xUpdSyokuzai()
Dim xTemp

On error Resume next

	afCreateWk=false

	xSql = "INSERT INTO WM_ﾚｼﾋﾟ ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",識別"
	xSql = xSql & ",削除ﾌﾗｸﾞ"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",食材CD"
	xSql = xSql & ",食材名"
	xSql = xSql & ",基本食材CD"
	xSql = xSql & ",基本食材名"
	xSql = xSql & ",特定食材CD"
	xSql = xSql & ",特定食材名"
	xSql = xSql & ",規格"
	xSql = xSql & ",数量"
	xSql = xSql & ",調理単位"
	xSql = xSql & ",単価"
	xSql = xSql & ",金額"
	xSql = xSql & ",ｶﾛﾘｰ"
	xSql = xSql & ",発注制御区分)"
	'SELECT
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSakuseiYMD & "'"
	xSql = xSql & ",0"
	xSql = xSql & ",0"
	xSql = xSql & ",WK_企業食材.大分類CD"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
	if Request("radSyokuzai")="0" then
		xSql = xSql & ",WK_企業食材.食材CD"
		xSql = xSql & ",WK_企業食材.食材名称"
 		xSql = xSql & ",''"
		xSql = xSql & ",''"
		xSql = xSql & ",''"
	else
 		xSql = xSql & ",''"
		xSql = xSql & ",''"
		xSql = xSql & ",WK_企業食材.食材CD"
		xSql = xSql & ",WK_企業食材.食材名称"
		xSql = xSql & ",WK_企業食材.規格"
	end if
	xSql = xSql & ",0"
	xSql = xSql & ",単位名称"
	xSql = xSql & ",ROUND(CASE WHEN WK_企業食材.調理倍率=0 THEN 0 ELSE 売価/WK_企業食材.調理倍率 END,2)"
	xSql = xSql & ",0"
	if Request("radSyokuzai")="0" then
		xSql = xSql & ",0"
	else
		xSql = xSql & ",Round(IsNull(M_ｶﾛﾘｰ.ｶﾛﾘｰ/M_ｶﾛﾘｰ.換算係数,0),1)"
	end if
	xSql = xSql & ",0"
	xSql = xSql & " FROM"
	'ﾒｲﾝ
	select case Request("radSyokuzai")
	case "0"
		xSql = xSql & " (SELECT 企業CD,基本食材CD 食材CD,大分類CD,中分類CD,調理単位CD,1 調理倍率,食材略称 食材名称"
		xSql = xSql & " ,標準単価 売価"
		xSql = xSql & " FROM M_基本食材"
		xSql = xSql & "  WHERE 企業CD=" & aplngKigyo  
		xSql = xSql & "  AND 基本食材CD Not IN (SELECT 基本食材CD FROM WM_ﾚｼﾋﾟ WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSakuseiYMD & "')"
		xSql = xSql & " ) WK_企業食材"
	case else
		if aplngTenpoCd="" then
			 xSql = xSql & " (SELECT M_企業仕入先.企業CD,企業食材CD 食材CD,大分類CD,中分類CD,調理単位CD,調理倍率,企業食材名称 食材名称"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "'"
			xSql = xSql & "  THEN CASE WHEN 新単価開始日>'" & apstrDate & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
			xSql = xSql & "  ELSE CASE WHEN 新新単価開始日>'" & apstrDate & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END END 売価"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 規格 ELSE 新規格 END 規格"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN VM_企業業態食材.仕入先CD ELSE VM_企業業態食材.新仕入先CD END 仕入先CD"
			xSql = xSql & " FROM VM_企業業態食材"
			xSql = xSql & " INNER JOIN M_企業仕入先"
			xSql = xSql & "         ON VM_企業業態食材.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & "        AND CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN VM_企業業態食材.仕入先CD ELSE VM_企業業態食材.新仕入先CD END = M_企業仕入先.仕入先CD"
			xSql = xSql & "  WHERE VM_企業業態食材.企業CD=" & aplngKigyo
			if aplngGyotaiCd<>"0" then
				xSql = xSql & "  AND 業態CD=" & aplngGyotaiCd 
			end if
			xSql = xSql & "  AND 企業食材CD Not IN (SELECT 特定食材CD FROM WM_ﾚｼﾋﾟ WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSakuseiYMD & "')"
			xSql = xSql & " UNION SELECT 企業CD,企業食材CD 食材CD,大分類CD,中分類CD,調理単位CD,調理倍率,企業食材名称 食材名称"
			xSql = xSql & " ,半製品原価 売価"
			xSql = xSql & " ,'' 規格,'',0"
			xSql = xSql & " FROM M_企業食材"
			xSql = xSql & "  WHERE 企業CD=" & aplngKigyo & " AND 半製品区分=1"  
			xSql = xSql & "  AND 企業食材CD Not IN (SELECT 特定食材CD FROM WM_ﾚｼﾋﾟ WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSakuseiYMD & "')"
			if Request("radMenuKbn")="1" then
				xSql = xSql & "  AND 企業食材CD <> '" & Request("hidmenuCd") & "'"
			end if
			xSql = xSql & " ) WK_企業食材"
		else
			xSql = xSql & " (SELECT VM_企業店舗食材.企業CD,企業食材CD 食材CD,大分類CD,中分類CD,調理単位CD,調理倍率,企業食材名称 食材名称"
			xSql = xSql & " ,CASE WHEN 半製品区分=1 THEN 半製品原価 ELSE CASE WHEN 新仕入先開始日>'" & apstrDate & "'"
			xSql = xSql & "  THEN CASE WHEN 新単価開始日>'" & apstrDate & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
			xSql = xSql & "  ELSE CASE WHEN 新新単価開始日>'" & apstrDate & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END END END 売価"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 規格 ELSE 新規格 END 規格"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
			xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN VM_企業店舗食材.仕入先CD ELSE VM_企業店舗食材.新仕入先CD END 仕入先CD"
			xSql = xSql & " FROM VM_企業店舗食材"
			xSql = xSql & "  LEFT JOIN M_企業仕入先"
			xSql = xSql & "         ON VM_企業店舗食材.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & "        AND CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN VM_企業店舗食材.仕入先CD ELSE VM_企業店舗食材.新仕入先CD END = M_企業仕入先.仕入先CD"
			xSql = xSql & "  WHERE VM_企業店舗食材.企業CD=" & aplngKigyo & " AND 店舗CD=" & aplngTenpoCd
			xSql = xSql & "    AND ((VM_企業店舗食材.半製品区分=0 AND NOT M_企業仕入先.仕入先CD IS NULL) OR VM_企業店舗食材.半製品区分=1)"
			xSql = xSql & "  AND 企業食材CD Not IN (SELECT 特定食材CD FROM WM_ﾚｼﾋﾟ WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSakuseiYMD & "')"
			if Request("radMenuKbn")="1" then
				xSql = xSql & "  AND 企業食材CD <> '" & Request("hidmenuCd") & "'"
			end if
			xSql = xSql & " ) WK_企業食材"
		end if
		xSql = xSql & " LEFT JOIN M_ｶﾛﾘｰ"
		xSql = xSql & "  ON WK_企業食材.企業CD=M_ｶﾛﾘｰ.企業CD"
		xSql = xSql & " AND WK_企業食材.食材CD=M_ｶﾛﾘｰ.企業食材CD"
		xSql = xSql & " AND WK_企業食材.仕入先CD=M_ｶﾛﾘｰ.業者CD"
		xSql = xSql & " AND IsNull(WK_企業食材.業者食材CD,'')=M_ｶﾛﾘｰ.業者食材CD"
	end select
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql & "   ON WK_企業食材.調理単位CD=M_単位.単位CD"
	'WHERE
	xSql = xSql & " WHERE WK_企業食材.企業CD=" & aplngKigyo
	if aplngDaibunrui<>"NOSELECT" then
		xSql = xSql & " AND 大分類CD = " & aplngDaibunrui
	end if
	if aplngTyubunrui<>"NOSELECT" then
		xSql = xSql & " AND 中分類CD = " & aplngTyubunrui
	end if
	if Request("radSyokuzai")="0" then
		if apintBSyokuCDFrom<>"" then
			xSql = xSql & " AND 食材CD >= '" & apintBSyokuCDFrom & "'"
		end if
		if apintBSyokuCDTo<>"" then
			xSql = xSql & " AND 食材CD <= '" & apintBSyokuCDTo & "'"
		end if
		if apintBSyokuName<>"" then
			xSql = xSql & " AND 食材名称 Like '%" & apintBSyokuName & "%'"
		end if
		if apintSyokuCDFrom<>"" or apintSyokuCDTo<>"" or apintSyokuName<>"" then
			xSql = xSql & " AND 食材CD IN ("
			xSql = xSql & " SELECT 基本食材CD FROM M_基本食材選択"
			xSql = xSql & " INNER JOIN ("
			if aplngTenpoCd="" then
				xSql = xSql & " SELECT 企業CD,企業食材CD FROM VM_企業業態食材"
				xSql = xSql & "  WHERE 企業CD=" & aplngKigyo
				if aplngGyotaiCd<>"0" then
					xSql = xSql & "    AND 業態CD=" & aplngGyotaiCd
				end if
				if apintSyokuCDFrom<>"" then
					xSql = xSql & " AND 企業食材CD>='" & apintSyokuCDFrom & "'"
				end if
				if apintSyokuCDTo<>"" then
					xSql = xSql & " AND 企業食材CD<='" & apintSyokuCDTo & "'"
				end if
				if apintSyokuName<>"" then
					xSql = xSql & " AND 企業食材名称 Like '%" & apintSyokuName & "%'"
				end if
				xSql = xSql & " UNION SELECT 企業CD,企業食材CD FROM M_企業食材"
				xSql = xSql & "       WHERE 企業CD=" & aplngKigyo & " AND 半製品区分=1"
				if apintSyokuCDFrom<>"" then
					xSql = xSql & " AND 企業食材CD>='" & apintSyokuCDFrom & "'"
				end if
				if apintSyokuCDTo<>"" then
					xSql = xSql & " AND 企業食材CD<='" & apintSyokuCDTo & "'"
				end if
				if apintSyokuName<>"" then
					xSql = xSql & " AND 企業食材名称 Like '%" & apintSyokuName & "%'"
				end if
				xSql = xSql & " GROUP BY 企業CD,企業食材CD) WK_関連付食材"
			else
				xSql = xSql & " SELECT 企業CD,企業食材CD FROM VM_企業店舗食材"
				xSql = xSql & "  WHERE 企業CD=" & aplngKigyo
				xSql = xSql & "    AND 店舗CD=" & aplngTenpoCd
				if apintSyokuCDFrom<>"" then
					xSql = xSql & " AND 企業食材CD>='" & apintSyokuCDFrom & "'"
				end if
				if apintSyokuCDTo<>"" then
					xSql = xSql & " AND 企業食材CD<='" & apintSyokuCDTo & "'"
				end if
				if apintSyokuName<>"" then
					xSql = xSql & " AND 企業食材名称 Like '%" & apintSyokuName & "%'"
				end if
				xSql = xSql & " GROUP BY 企業CD,企業食材CD) WK_関連付食材"
			end if
			xSql = xSql & "  ON M_基本食材選択.企業CD=WK_関連付食材.企業CD"
			xSql = xSql & " AND M_基本食材選択.企業食材CD=WK_関連付食材.企業食材CD)"
		end if
	else
		if apintSyokuCDFrom<>"" then
			xSql = xSql & " AND 食材CD >= '" & apintSyokuCDFrom & "'"
		end if
		if apintSyokuCDTo<>"" then
			xSql = xSql & " AND 食材CD <= '" & apintSyokuCDTo & "'"
		end if
		if apintSyokuName<>"" then
			xSql = xSql & " AND 食材名称 Like '%" & apintSyokuName & "%'"
		end if
		if apintBSyokuCDFrom<>"" or apintBSyokuCDTo<>"" or apintBSyokuName<>"" then
			xSql = xSql & " AND 食材CD IN ("
			xSql = xSql & " SELECT 企業食材CD FROM M_基本食材選択"
			xSql = xSql & " INNER JOIN (SELECT 企業CD,基本食材CD FROM M_基本食材"
			xSql = xSql & "              WHERE 企業CD=" & aplngKigyo
			if apintBSyokuCDFrom<>"" then
				xSql = xSql & " AND 企業食材CD>='" & apintBSyokuCDFrom & "'"
			end if
			if apintBSyokuCDTo<>"" then
				xSql = xSql & " AND 企業食材CD<='" & apintBSyokuCDTo & "'"
			end if
			if apintBSyokuName<>"" then
				xSql = xSql & " AND 食材略称 Like '%" & apintBSyokuName & "%'"
			end if
			xSql = xSql & ") WK_関連付食材"
			xSql = xSql & "  ON M_基本食材選択.企業CD=WK_関連付食材.企業CD"
			xSql = xSql & " AND M_基本食材選択.基本食材CD=WK_関連付食材.基本食材CD)"
		end if
	end if
	objConn.execute xSql
	
	if Err.number<>0 then
		call asErrorHTML(99)
		exit function
	end if
	
	if Request("radSyokuzai")="0" then
	'基本食材選択時
		xSql = " SELECT "
		xSql = xSql & " 基本食材CD "
		xSql = xSql & " FROM WM_ﾚｼﾋﾟ"
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
		xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'" 
		xSql = xSql & " AND 識別=0" 
		xSql = xSql & " ORDER BY 1"
		select case cfMkArraySearchData(xSql,xCnt,xKSyokuzai,false)
		case SQL_NG
		'Dbエラー時処理
			call asErrorHTML(99)
			exit Function
		case SQL_SUCCESS
			for xIdx=0 to xCnt-1
				xSql = "SELECT TOP 1"
				xSql = xSql & " WK_ﾒｲﾝ.調理倍率" 
				xSql = xSql & ",CASE WHEN WK_食材.新仕入先開始日>'" & apstrDate & "'"
				xSql = xSql & "  THEN CASE WHEN WK_食材.新単価開始日>'" & apstrDate & "' THEN WK_食材.店舗旧売価 ELSE WK_食材.店舗新売価 END"
				xSql = xSql & "  ELSE CASE WHEN WK_食材.新新単価開始日>'" & apstrDate & "' THEN WK_食材.新店舗旧売価 ELSE WK_食材.新店舗新売価 END END 売価"
				xSql = xSql & ",CASE WHEN WK_食材.新仕入先開始日>'" & apstrDate & "' THEN WK_食材.規格 ELSE WK_食材.新規格 END 規格"
				xSql = xSql & ",WK_ﾒｲﾝ.企業食材CD" 
				xSql = xSql & ",WK_食材.企業食材名称" 
				xSql = xSql & ",Round(IsNull(M_ｶﾛﾘｰ.ｶﾛﾘｰ/M_ｶﾛﾘｰ.換算係数,0),1)"
				xSql = xSql & " FROM (SELECT * FROM M_基本食材選択 WHERE 企業CD=" & aplngKigyo & " AND 基本食材CD='" & xKSyokuzai(0,xIdx) & "') WK_ﾒｲﾝ"
				if aplngTenpoCd="" then
					xSql = xSql & " INNER JOIN (SELECT * FROM VM_企業業態食材 WHERE 企業CD=" & aplngKigyo & " AND 業態CD=" & aplngGyotaiCd & ") WK_食材"
				else
					xSql = xSql & " INNER JOIN (SELECT * FROM VM_企業店舗食材 WHERE 企業CD=" & aplngKigyo & " AND 店舗CD=" & aplngTenpoCd & ") WK_食材"
				end if
				xSql = xSql & "  ON WK_ﾒｲﾝ.企業CD=WK_食材.企業CD"
				xSql = xSql & " AND WK_ﾒｲﾝ.企業食材CD=WK_食材.企業食材CD"
				xSql = xSql & " LEFT JOIN M_ｶﾛﾘｰ"
				xSql = xSql & "  ON WK_食材.企業CD=M_ｶﾛﾘｰ.企業CD"
				xSql = xSql & " AND WK_食材.企業食材CD=M_ｶﾛﾘｰ.企業食材CD"
				xSql = xSql & " AND IsNull((CASE WHEN WK_食材.新仕入先開始日>'" & apstrDate & "' THEN WK_食材.業者食材CD ELSE WK_食材.新業者食材CD END),'')=M_ｶﾛﾘｰ.業者食材CD"
				xSql = xSql & " ORDER BY WK_ﾒｲﾝ.優先順位"
				select case cfMkArraySearchData(xSql,xTemp,xUpdSyokuzai,false)
				case SQL_NG
				'Dbエラー時処理
					call asErrorHTML(99)
					exit Function
				case SQL_SUCCESS
					xSql = "UPDATE WM_ﾚｼﾋﾟ SET"
					if xUpdSyokuzai(0,0) = "0" then
						xSql = xSql & " 単価=" & xUpdSyokuzai(1,0)
					else
						xSql = xSql & " 単価=" & xUpdSyokuzai(1,0)/xUpdSyokuzai(0,0) 
					end if
					xSql = xSql & ",規格='" & xUpdSyokuzai(2,0) & "'"
					xSql = xSql & ",食材CD='" & xUpdSyokuzai(3,0) & "'"
					xSql = xSql & ",食材名='" & xUpdSyokuzai(4,0) & "'"
					xSql = xSql & ",ｶﾛﾘｰ=" & xUpdSyokuzai(5,0) 
					xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
					xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'" 
					xSql = xSql & " AND 基本食材CD='" & xKSyokuzai(0,xIdx) & "'" 
					xSql = xSql & " AND 識別=0" 
					objConn.execute xSql
	
					if Err.number<>0 then
						call asErrorHTML(99)
						exit function
					end if
				end select
				
			next
		end select
	end if
	
	afCreateWk=true

End function
%>

<%
function afGetWk()
'************************************************************************
'*  関数名　　: afGetWk() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/14 Ver 001 新規作成 山村
'************************************************************************
Dim xSql

On error Resume next

	afGetWk=false

	'	ワークファイルをSELECT
	xSql = " SELECT " 
	if Request("radSyokuzai")="0" then
		xSql = xSql & " 基本食材CD"
		xSql = xSql & ",基本食材名" 
	else
		xSql = xSql & "特定食材CD"
		xSql = xSql & ",特定食材名" 
	end if
	xSql = xSql & ",規格" 
	xSql = xSql & ",調理単位" 
	xSql = xSql & ",単価" 
	xSql = xSql & ",削除ﾌﾗｸﾞ 選択ﾌﾗｸﾞ" 
	xSql = xSql & " FROM WM_ﾚｼﾋﾟ"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
	xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'" 
	xSql = xSql & " AND 識別=0" 
	xSql = xSql & " ORDER BY 1"

	'検索結果を配列に格納
	apblnResult = cfMkSearchTbl(xSql,apintKensakuHoukou,Cint(apintHyoujiKensu),apintRcdNum,aplngSyokuzaiCnt,apstrSyokuzaiData,false)

	select case apblnResult
	case SQL_NG 
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		call asErrorHTML(1)
		exit function
	end select
		
	afGetWk=true

End function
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
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田 
'*  　　　　　: 2005/01/21 Ver 002 検索条件追加 By:Motono
'************************************************************************
Dim xIdx
Dim xButtonBack
Dim xButtonNext
Dim xCheck
Dim xHed
Dim xInputType

Const COL_SYOKUCD=0
Const COL_SYOKUNM=1
Const COL_KIKAKU=2
Const COL_RECIPETANI=3
Const COL_TANKA=4
Const COL_SENTAKU=5

'HTML作成	
%>
	
	<body onload="CommandRedrawOK();">

	<!--ボタン・件数部-->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="920px" height="100%">
	<TR valign="top"><td>
	<form method="post" name="frmSyokuzai" target="_self" onsubmit="return false">
	<div id="Layer_Top" style="width:900px; height:50px; z-index:1; left:5px; top: 5px;overflow: hidden;">
<%
	'改ページボタン表示判別
	select case apblnResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmSyokuzai.hidKensakuHoukou.value=1;frmSyokuzai.submit();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmSyokuzai.hidKensakuHoukou.value=2;frmSyokuzai.submit();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmSyokuzai.hidKensakuHoukou.value=2;frmSyokuzai.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmSyokuzai.hidKensakuHoukou.value=1;frmSyokuzai.submit();'>"
	end select
	
	if apintOpenPhase<>"" then
		xHed="指定食材"
		xInputType="radio"
		xOnclick="parent.fraCommand.ajJikko();"
	else
		xHed="選択"
		xInputType="checkbox"
		xOnclick=""
	end if
%>
		<!-- ボタン表示(ボタン全使用可) -->
		<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="1">
		<td width="25%" align="right"><%=xButtonBack%></td>
		<td NOWRAP align="center" width="40%">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aplngSyokuzaiCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(aplngSyokuzaiCnt)+clng(apintHyoujiKensu)-1)\clng(apintHyoujiKensu)
					if xIdx = clng(apintRcdNum)/clng(apintHyoujiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aplngSyokuzaiCnt)+clng(apintHyoujiKensu)-1)\clng(apintHyoujiKensu) %>ページ）
				</font></td></tr>
			</table></td>
		<td align="left" width="33%"><%=xButtonNext%></td></tr>
	</table>

	<TABLE WIDTH="900px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		   bordercolor		=<%=MASTER_TABLE_BORDERCOLOR%> 
		   bordercolordark	=<%=MASTER_TABLE_BORDERCOLORDARK%> 
		   bordercolorlight	=<%=MASTER_TABLE_BORDERCOLORLIGHT%>>
	<tr height="23px" bgcolor=<%=MASTER_TABLE_TITLE%> >
		<td noWrap width="13%" ALIGN="center"><font color="white">食材コード</font></td>
		<td noWrap width="45%" ALIGN="center"><font color="white">食材名</font></td>
		<td noWrap width="17%" ALIGN="center"><font color="white">規格</font></td>
		<td noWrap width="9%" ALIGN="center"><font color="white">調理単位</font></td>
		<td noWrap width="9%" ALIGN="center"><font color="white">単価</font></td>
		<td noWrap width="7%" ALIGN="center"><font color="white"><%=xHed%></font></td></tr></table>
	</div>
	<div id="Layer_Buttom" style="position:static; width:920px; height:80%; z-index:1; left:5px; top: 5px;overflow: auto;">
	<TABLE WIDTH="900px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		   bordercolor		=<%=MASTER_TABLE_BORDERCOLOR%> 
		   bordercolordark	=<%=MASTER_TABLE_BORDERCOLORDARK%> 
		   bordercolorlight	=<%=MASTER_TABLE_BORDERCOLORLIGHT%>>
<%
	for xIdx = 0 to ubound(apstrSyokuzaiData,2)		
		if apstrSyokuzaiData(COL_SENTAKU,xIdx)="1" then
			xCheck="checked"
		else
			xCheck=""
		end if
%>
	<tr height="23px" bgcolor=<%=MASTER_TABLE_FIELD%> >
		<td noWrap  width="13%" ALIGN="right"><%=apstrSyokuzaiData(COL_SYOKUCD,xIdx)%>
			<INPUT type="hidden" name="hidSyokuzaiCD" value="<%=apstrSyokuzaiData(COL_SYOKUCD,xIdx)%>"></td>
		<td noWrap  width="45%" ALIGN="left"><%=apstrSyokuzaiData(COL_SYOKUNM,xIdx)%></td>
		<td noWrap  width="17%" ALIGN="left"><%=cfSetSpace(apstrSyokuzaiData(COL_KIKAKU,xIdx))%></td>
		<td noWrap  width="9%" ALIGN="left"><%=cfSetSpace(apstrSyokuzaiData(COL_RECIPETANI,xIdx))%></td>
		<td noWrap  width="9%" ALIGN="right"><%=FormatNumber(cfSetZero(apstrSyokuzaiData(COL_TANKA,xIdx)),2,-1,0,-1)%></td>
		<td align="center">
			<INPUT type="<%=xInputType%>" name="chkSentaku" value="<%=apstrSyokuzaiData(COL_SYOKUCD,xIdx)%>" <%=xCheck%> onclick="<%=xOnclick%>"></td></tr>
<%
	next	
%>
	</TABLE>
	</div>
		<INPUT type="hidden" name="hidRcdNumber" value="<%=apintRcdNum%>">
		<INPUT type="hidden" name="selHyoujiKensuList" value="<%=apintHyoujiKensu%>">
		<input type="hidden" name="selDaibunruiList" value="<%=aplngDaibunrui%>">
		<input type="hidden" name="selTyubunruiList" value="<%=aplngTyubunrui%>">
		<input type="hidden" name="selGyotaiList" value="<%=aplngGyotaiCd%>">
		<input type="hidden" name="selTenpoList" value="<%=aplngTenpoCd%>">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidKousinPhase" value="0">
		<INPUT type="hidden" name="hidWkTime" value="<%=apstrSakuseiYMD%>">
		<INPUT type="hidden" name="txtFrom" value="<%=apintSyokuCDFrom%>">
		<INPUT type="hidden" name="txtTo" value="<%=apintSyokuCDTo%>">
		<INPUT type="hidden" name="txtName" value="<%=apintSyokuName%>">
		<INPUT type="hidden" name="radSyokuzai" value="<%=Request("radSyokuzai")%>">
		<INPUT type="hidden" name="hidOpenPhase" value="<%=apintOpenPhase%>">
	</td></tr></table>
	</form>
	</BODY>
	</HTML>

<%
end sub
%>




<%
Function afUpdWk()
'************************************************************************
'*  関数名　　: Function afUpdWk() 
'*  版数　　　: 001
'*  機能概要　: 選択された項目をWKファイルに更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/09 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2005/06/02 Ver 002 項目追加(発注制御区分)  by toho大森
'************************************************************************
Dim xSql

On error resume next

	afUpdWk=false
	
	objConn.BeginTrans
	
	xSql = "UPDATE WM_ﾚｼﾋﾟ SET"
	xSql = xSql & " 削除ﾌﾗｸﾞ=0" 
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'"
	xSql = xSql & " AND 識別=0"
	if Request("radSyokuzai")="1" then
		xSql = xSql & " AND 特定食材CD IN ('" & Replace(Replace(Request("hidSyokuzaiCD"),",","','")," ","") & "')"
	else
		xSql = xSql & " AND 基本食材CD IN ('" & Replace(Replace(Request("hidSyokuzaiCD"),",","','")," ","") & "')"
	end if
		
	objConn.execute xSql
	
	if Err.number<>0 then
		objConn.RollbackTrans
		call asErrorHTML(99)
		exit function
	end if

	xSql = "UPDATE WM_ﾚｼﾋﾟ SET"
	xSql = xSql & " 削除ﾌﾗｸﾞ=1" 
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'"
	xSql = xSql & " AND 識別=0"
	if Request("radSyokuzai")="1" then
		xSql = xSql & " AND 特定食材CD IN ('" & Replace(Replace(Request("chkSentaku"),",","','")," ","") & "')"
	else
		xSql = xSql & " AND 基本食材CD IN ('" & Replace(Replace(Request("chkSentaku"),",","','")," ","") & "')"
	end if
		
	objConn.execute xSql
	
	if Err.number<>0 then
		objConn.RollbackTrans
		call asErrorHTML(99)
		exit function
	end if

	if Request("hidKousinPhase")="1" then
	'選択実行
		xSql = "UPDATE WM_ﾚｼﾋﾟ SET"
		xSql = xSql & " 削除ﾌﾗｸﾞ=0" 
		xSql = xSql & ",識別=1" 
		if apintOpenPhase<>"" then
			xSql = xSql & ",ｶﾛﾘｰ=WK_食材.ｶﾛﾘｰ" 
			xSql = xSql & ",特定食材CD=WK_食材.特定食材CD" 
			xSql = xSql & ",特定食材名=WK_食材.特定食材名" 
			xSql = xSql & ",単価=WK_食材.単価" 
			xSql = xSql & ",規格=WK_食材.規格" 
			xSql = xSql & " FROM (SELECT 特定食材CD,特定食材名,単価,規格,ｶﾛﾘｰ FROM WM_ﾚｼﾋﾟ"
			xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
			xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'"
			xSql = xSql & " AND 識別=0"
			xSql = xSql & " AND 削除ﾌﾗｸﾞ=1) WK_食材"
		end if
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & " AND 作成日時='" & apstrSakuseiYMD & "'"
		if apintOpenPhase<>"" then
			xSql = xSql & " AND 識別=1"
			xSql = xSql & " AND 基本食材CD='" & apintOpenPhase & "'"
		else
			xSql = xSql & " AND 識別=0"
			xSql = xSql & " AND 削除ﾌﾗｸﾞ=1"
		end if
				
		objConn.execute xSql
	
		if Err.number<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
			exit function
		end if
	end if
	
	objConn.CommitTrans
	
	afUpdWk=true

end Function
%>

<%
Function afDelWK()
'************************************************************************
'*  関数名　　: Function afDelWK() 
'*  版数　　　: 001
'*  機能概要　: 再度検索されたとき、処理のはじめに食材選択されたものを削除する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/04/11 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim xSql

	'初期クリア
	afDelWK = false

	xSql = " DELETE FROM WM_ﾚｼﾋﾟ WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSakuseiYMD & "' AND 識別=0" 

	objConn.execute xSql
	
	If ERR.NUMBER <> 0 Then
		call asErrorHTML(99)
	End If
	
	afDelWK = true

end Function
%>

<%
Sub asSubmit()
'************************************************************************
'*  関数名　　: Sub asSubmit() 
'*  版数　　　: 001
'*  機能概要　: 更新成功時、食材画面を閉じ、レシピ画面を再表示する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
%>
	<body onload="top.window.opener.frmKoushin.hidPhase.value=2;
				  top.window.opener.frmKoushin.submit();">

	</body>
	</html>
<%	
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'************************************************************************
Dim xMsg

	select case cint(pErr)
	case "1"
		xMsg="検索データがありませんでした"
	case 100
		xMsg="データベースの接続に失敗しました（管理者へお問い合わせください）"
	case else
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
%>
	<BODY onload="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong><%=xMsg%></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
