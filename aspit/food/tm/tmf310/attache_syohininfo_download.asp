<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai.asp
'*  版数		: 002
'*  機能概要	: 商品情報ダウンロード
'*  備考		: レシピマスタ
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><%= P_CON_TITLE_BROWSER%></title>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<base target="_top">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

function asShoriWindowOpen(xValue){
	var xExe;
		
	xExe = frmResult.hidExe.value + " " + xValue;
	csOpenStatusWin(frmResult.hidSessionID.value,frmResult.hidDateTime.value,5,xExe,frmResult.hidStyle.value);
}
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
		
	url = '../../../food/common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindowRecipe',option)

}
function csExecute(xFlg){

	document.frmResult.hidPhase.value=xFlg;
	document.frmResult.submit();
		
}
//-->
</script>

<%
	'◆定数
	Const FILE_TEMPLATE_ID = "7"
	
	'■変数
	Dim agPhase				'ﾌｪｰｽﾞ
	Dim xSql				'SQL文
	Dim agintKigyoCd		'ログイン企業CD
	Dim agintTenpoCd        'ログイン店舗CD
	Dim agstrDateTime       '現在日時
	Dim agstrSessionID      'ｾｯｼｮﾝID
	Dim xExe
	Dim agstrOutPutPath
	Dim agstrOutPutFile
	Dim apstrLogName		'ログ出力用名称
	
	Dim agstrTenpoCd  		'店舗コード
	Dim agstrGyotaiCd 		'業態コード
	Dim agstrMenuCd   		'メニューコード
	Dim agstrOldNewKbn		'新旧区分
	Dim agstrRecipeKbn		'ﾚｼﾋﾟ設定区分
	Dim apstrTaisyobi		'画面対象日
	Dim agstrMenuKbn		'ﾒﾆｭｰ区分
	
	Dim agstrGetFoodData()  '表示対象食材
	
	'主処理
	Call Main()
%>

<%	
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引数取得
	agPhase        = Request("hidPhase")
	apstrLogName   = cfRequestToCStr("hidLogName")
	agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	agstrDateTime  = cfSetDatetime			'現在日時
	
	'DB接続
    If Not cfConnectDatabase() Then
		Call asDisplayMsg(99)
		Exit Sub
    End If
    
    'パラメータ設定
    agstrTenpoCd   = CStr(Request("hidSelTenpoCd"))
	agstrMenuCd    = CStr(Request("hidSelMenuCd"))
	agstrGyotaiCd  = CStr(Request("hidSelGyotaiCd"))
	agstrRecipeKbn = CStr(Request("hidRecipeKbn"))
	agstrMenuKbn   = CStr(Request("hidMenuKbn"))
	
	apstrTaisyobi      = CStr(Request("hidTaisyobi"))
	If apstrTaisyobi = "" Then
		apstrTaisyobi = Format(now,"yyyy/mm/dd")
	End If
	agstrOldNewKbn = CStr(Request("hidOldNewKbn"))
	If agstrOldNewKbn = "" Then
		agstrOldNewKbn = "0"
	End If
    
	'JAVA側処理終了後ファイルダウンロード
	If CStr(agPhase) = "200" Then
		If Not(afCSVDL()) Then
			Call asDisplayMsg(4)
			Exit Sub
		End If
	End If
	
	Select Case CStr(agPhase)
	
		Case P_CON_SHORI_MODE_SYOHIN_INFO_DOWNLOAD
			'DBを検索し、対象データをWKに保存する
			If Not afGetSyokuzaiData() Then
				asDisplayMsg(99)
				Exit Sub
			End If
	
			'関連付ﾏｽﾀと紐付け、メーカーコード他をUPDATEする
			If Not afUpdateKeyItem() Then
				Call asDisplayMsg(99)
				Exit Sub
			End If
		
		Case "100"
			agstrOutPutPath = Request("hidOutPutPath")
			agstrOutPutFile = Request("hidOutPutFile")
			
	End Select
	
	asDisplayMsg(agPhase)
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>


<%
function afGetSyokuzaiData()
'************************************************************************
'*  関数名　　: afGetSyokuzaiData()
'*  版数　　　: 001
'*  機能概要　: 対象ﾒﾆｭｰ情報取得(WK登録)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xResult
Dim xKSyokuzai()
Dim xUpdSyokuzai()
Dim xData()
Dim xCnt
Dim xIdx
Dim xTemp
Dim xParameterList

	'初期値
	afGetSyokuzaiData = false
	
	'半製品時の取得項目を設定すること。

	Set xParameterList = New ParameterList
	
	'食材時
	xSql = "INSERT INTO WM_商品ﾚｼﾋﾟ原価表 ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",食材CD"
	xSql = xSql & ",食材名"
	xSql = xSql & ",基本食材CD"
	xSql = xSql & ",基本食材名"
	xSql = xSql & ",特定食材CD"
	xSql = xSql & ",特定食材名"
	xSql = xSql & ",数量"
	xSql = xSql & ",単価"
	xSql = xSql & ",メーカーコード"
	xSql = xSql & ",メーカープライベートコード"
	xSql = xSql & ",共通商品コード"
	xSql = xSql & ",ﾒﾆｭｰ名称"
	xSql = xSql & ",開始日"
	xSql = xSql & ",終了日"
	xSql = xSql & ",売価"
	xSql = xSql & ",原価"
	xSql = xSql & ",原価率"
	xSql = xSql & ",半製品フラグ"
	xSql = xSql & ",自社登録フラグ"
	xSql = xSql & ",単位"
	xSql = xSql & ")"
	'SELECT
	xSql = xSql & " SELECT"
	xSql = xSql & " ?"
	Call xParameterList.AddVarchar(agstrSessionID, 20)		'セッションID
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(agstrDateTime, 19)		'作成日時
	xSql = xSql & ",IsNull(WK_企業食材.大分類CD,M_基本食材.大分類CD)"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.基本食材CD"
	xSql = xSql & ",IsNull(M_基本食材.食材略称,'')"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.食材CD"
	xSql = xSql & ",IsNull(WK_企業食材.企業食材名称,'')"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.使用数量"
	xSql = xSql & ",CASE WHEN 売価 is Null THEN M_基本食材.標準単価 ELSE ROUND(CASE WHEN 調理倍率=0 THEN 0 ELSE 売価/調理倍率 END,2) END"	
	xSql = xSql & ",null "
	xSql = xSql & ",null "		
	xSql = xSql & ",null "		
	
	if agstrMenuKbn = "0" then
		'食材
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰ名称 "
		xSql = xSql & ", WK_ﾒﾆｭｰ.予約日 "
		xSql = xSql & ", WK_ﾒﾆｭｰ.終了日 "
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰ売価 "
		xSql = xSql & ", WK_ﾒﾆｭｰ.原価 "
		xSql = xSql & ", WK_ﾒﾆｭｰ.原価率 "
		xSql = xSql & ", 0 "
	else
		'半製品
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰ名称"
		xSql = xSql & ",null"
		xSql = xSql & ",null"
		xSql = xSql & ",null"
		xSql = xSql & ",半製品原価"
		xSql = xSql & ",null"
		xSql = xSql & ", 1 "
	end if
	
	xSql = xSql & ",null "	
	xSql = xSql & ",単位名称"
		
	'FROM句
	xSql = xSql & " FROM"
	
	'ﾒｲﾝ
	select case cint(agstrRecipeKbn)
	case P_CON_RECIPEKBN_TENPO
		'店舗のとき
		xSql = xSql & " (SELECT 企業CD,店舗CD KeyCD,ﾒﾆｭｰCD,基本食材CD,食材CD,使用数量,発注制御区分 FROM M_店舗ﾚｼﾋﾟ"
		xSql = xSql & "  WHERE 企業CD=? AND 店舗CD=? AND ﾒﾆｭｰCD=?" 
		Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
		Call xParameterList.AddNumeric(agstrTenpoCd, 4, 0)			'店舗CD
		Call xParameterList.AddVarchar(agstrMenuCd, 20)				'ﾒﾆｭｰCD
		xSql = xSql & "   AND ﾒﾆｭｰ区分=? AND 新旧区分=?"
		Call xParameterList.AddNumeric(agstrMenuKbn, 1, 0)			'ﾒﾆｭｰ区分
		Call xParameterList.AddNumeric(agstrOldNewKbn, 1, 0)		'新旧区分
		
		xSql = xSql & " ) WK_ﾚｼﾋﾟ"
	case else
		'業態の時
		xSql = xSql & " (SELECT 企業CD,業態CD KeyCD,ﾒﾆｭｰCD,基本食材CD,食材CD,使用数量,発注制御区分 FROM M_ﾚｼﾋﾟ"
		
		if cint(agstrRecipeKbn) = P_CON_RECIPEKBN_KIGYO then
			xSql = xSql & "  WHERE 企業CD=? AND 業態CD=0" & " AND ﾒﾆｭｰCD=?" 
			Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
			Call xParameterList.AddVarchar(agstrMenuCd, 20)				'ﾒﾆｭｰCD
		else
			xSql = xSql & "  WHERE 企業CD=? AND 業態CD=? AND ﾒﾆｭｰCD=?" 
			Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
			Call xParameterList.AddNumeric(agstrGyotaiCd, 4, 0)			'業態CD
			Call xParameterList.AddVarchar(agstrMenuCd, 20)				'ﾒﾆｭｰCD
		end if
		
		xSql = xSql & "   AND ﾒﾆｭｰ区分=? AND 新旧区分=?  AND ﾚｼﾋﾟ区分=?"
		Call xParameterList.AddNumeric(agstrMenuKbn, 1, 0)			'ﾒﾆｭｰ区分
		Call xParameterList.AddNumeric(agstrOldNewKbn, 1, 0)		'新旧区分
		Call xParameterList.AddNumeric(agstrRecipeKbn, 1, 0)		'レシピ設定単位
		xSql = xSql & " ) WK_ﾚｼﾋﾟ"
	end select
	
	'JOIN
	xSql = xSql & " LEFT JOIN M_基本食材"
	xSql = xSql & "  ON WK_ﾚｼﾋﾟ.企業CD=M_基本食材.企業CD"
	xSql = xSql & " AND WK_ﾚｼﾋﾟ.基本食材CD=M_基本食材.基本食材CD"
	
	'食材ﾏｽﾀJOIN
	if agstrTenpoCd<>"" and agstrTenpoCd<>"0" then
		'店舗選択の時
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称"
		xSql = xSql & " ,CASE WHEN 半製品区分=1 THEN 半製品原価 ELSE CASE WHEN 新仕入先開始日>?"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & "  THEN CASE WHEN 新単価開始日>? THEN 店舗旧売価 ELSE 店舗新売価 END"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & "  ELSE CASE WHEN 新新単価開始日>? THEN 新店舗旧売価 ELSE 新店舗新売価 END END END 売価"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>? THEN 規格 ELSE 新規格 END 規格"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>? THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>? THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " FROM VM_企業店舗食材"
		xSql = xSql & "  WHERE 企業CD=? AND 店舗CD=?"
		Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
		Call xParameterList.AddNumeric(agstrTenpoCd, 4, 0)			'店舗CD
		xSql = xSql & " ) WK_企業食材"
		xSql = xSql & "  ON WK_ﾚｼﾋﾟ.企業CD=WK_企業食材.企業CD"
		xSql = xSql & " AND WK_ﾚｼﾋﾟ.食材CD=WK_企業食材.企業食材CD"
	else
		'業態選択の時
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>?"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & "  THEN CASE WHEN 新単価開始日>? THEN 店舗旧売価 ELSE 店舗新売価 END"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & "  ELSE CASE WHEN 新新単価開始日>? THEN 新店舗旧売価 ELSE 新店舗新売価 END END 売価"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>? THEN 規格 ELSE 新規格 END 規格"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>? THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>? THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
		xSql = xSql & " FROM VM_企業業態食材"
		xSql = xSql & "  WHERE 企業CD=?"
		Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
		if agstrGyotaiCd <>"0" then
			xSql = xSql & "  AND 業態CD=?"
			Call xParameterList.AddNumeric(agstrGyotaiCd, 4, 0)			'業態CD
		end if
		xSql = xSql & " UNION SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称"
		xSql = xSql & " ,半製品原価 売価"
		xSql = xSql & " ,'' 規格,'',0"
		xSql = xSql & " FROM M_企業食材"
		xSql = xSql & "  WHERE 企業CD=? AND 半製品区分=1"  
		Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
		xSql = xSql & " ) WK_企業食材"
		xSql = xSql & "  ON WK_ﾚｼﾋﾟ.企業CD=WK_企業食材.企業CD"
		xSql = xSql & " AND WK_ﾚｼﾋﾟ.食材CD=WK_企業食材.企業食材CD"
	end if

    'ﾒﾆｭｰﾏｽﾀJOIN
    '食材
    if agstrMenuKbn = "0" then
		if agstrTenpoCd<>"" and agstrTenpoCd<>"0" then
			'店舗選択の時
			xSql = xSql & " LEFT JOIN " 
			xSql = xSql & "(SELECT ﾒﾆｭｰ名称, 予約日, 終了日, 売価 as ﾒﾆｭｰ売価, 原価, 原価率,  " 
			xSql = xSql & "ﾒﾆｭｰCD, 業態CD,M_店舗ﾒﾆｭｰ.企業CD,M_店舗ﾒﾆｭｰ.店舗CD FROM M_店舗ﾒﾆｭｰ "
			xSql = xSql & "LEFT JOIN " 
			xSql = xSql & "M_店舗ﾒﾆｭｰ部門 on M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗ﾒﾆｭｰ.企業CD and " 
			xSql = xSql & "M_店舗ﾒﾆｭｰ部門.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD and "
			xSql = xSql & "M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
			xSql = xSql & "WHERE "
			xSql = xSql & "M_店舗ﾒﾆｭｰ.店舗CD = ? "
			Call xParameterList.AddNumeric(agstrTenpoCd, 4, 0)			'店舗CD
			xSql = xSql & ")WK_ﾒﾆｭｰ "
			xSql = xSql & "ON "
			xSql = xSql & "WK_ﾒﾆｭｰ.ﾒﾆｭｰCD = WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD and "
			xSql = xSql & "WK_ﾒﾆｭｰ.企業CD = WK_ﾚｼﾋﾟ.企業CD "
		else
			'業態選択の時
			xSql = xSql & " LEFT JOIN " 
			xSql = xSql & "(SELECT ﾒﾆｭｰ名称, 予約日, 終了日, 売価 as ﾒﾆｭｰ売価, 原価, 原価率,ﾒﾆｭｰCD, 業態CD, 企業CD  FROM M_ﾒﾆｭｰ) WK_ﾒﾆｭｰ " 		
			xSql = xSql & "ON "
			xSql = xSql & "WK_ﾒﾆｭｰ.ﾒﾆｭｰCD = WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD and "
			xSql = xSql & "WK_ﾒﾆｭｰ.企業CD = WK_ﾚｼﾋﾟ.企業CD and "
			xSql = xSql & "WK_ﾒﾆｭｰ.業態CD = WK_ﾚｼﾋﾟ.KEYCD "	
		end if
	else
		'半製品選択の時
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT 企業食材名称 as ﾒﾆｭｰ名称, 企業CD, 企業食材CD,半製品原価 "
		xSql = xSql & "FROM M_企業食材) WK_ﾒﾆｭｰ "
		xSql = xSql & "ON "
		xSql = xSql & "WK_ﾒﾆｭｰ.企業CD = WK_ﾚｼﾋﾟ.企業CD and "
		xSql = xSql & "WK_ﾒﾆｭｰ.企業食材CD = ? "
		Call xParameterList.AddVarchar(agstrMenuCd, 20)				'ﾒﾆｭｰCD
	end if
	
	xSql = xSql & "LEFT JOIN M_単位 "
	xSql = xSql & "ON IsNull(WK_企業食材.調理単位CD,M_基本食材.調理単位CD)=M_単位.単位CD "
	
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afGetSyokuzaiData(attache_syohininfo_download.asp):食材時", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		call asDisplayMsg(99)
		Exit Function
	end if

	Set xParameterList = New ParameterList
	'基本食材選択時
	xSql = " SELECT "
	xSql = xSql & " 基本食材CD "
	xSql = xSql & " FROM WM_商品ﾚｼﾋﾟ原価表"
	xSql = xSql & " WHERE SESSIONID=?" 
	Call xParameterList.AddVarchar(agstrSessionID, 20)	'ｾｯｼｮﾝID
	xSql = xSql & " AND 作成日時=?" 
	Call xParameterList.AddVarchar(agstrDateTime, 19)	'作成日時
	xSql = xSql & " AND 特定食材CD=''" 
	xSql = xSql & " ORDER BY 1"
	select case cfMkArraySearchData_Param(xSql,xParameterList,xCnt, xKSyokuzai,"afGetSyokuzaiData(attache_syohininfo_download.asp):基本食材選択時", apstrLogName, apblnConst_DebugMode)
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit Function
	case SQL_SUCCESS
		for xIdx=0 to xCnt-1
			
			Set xParameterList = New ParameterList
			
			xSql = "SELECT TOP 1"
			xSql = xSql & " WK_ﾒｲﾝ.調理倍率" 
			xSql = xSql & ",CASE WHEN WK_食材.新仕入先開始日>?"
			Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
			xSql = xSql & "  THEN CASE WHEN WK_食材.新単価開始日>? THEN WK_食材.店舗旧売価 ELSE WK_食材.店舗新売価 END"
			Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
			xSql = xSql & "  ELSE CASE WHEN WK_食材.新新単価開始日>? THEN WK_食材.新店舗旧売価 ELSE WK_食材.新店舗新売価 END END 売価"
			Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
			xSql = xSql & ",CASE WHEN WK_食材.新仕入先開始日>? THEN WK_食材.規格 ELSE WK_食材.新規格 END 規格"
			Call xParameterList.AddVarchar(apstrTaisyobi, 10)				'対象日
			xSql = xSql & ",WK_ﾒｲﾝ.企業食材CD" 
			xSql = xSql & ",WK_食材.企業食材名称" 
			xSql = xSql & " FROM (SELECT * FROM M_基本食材選択 WHERE 企業CD=? AND 基本食材CD=?) WK_ﾒｲﾝ"
			Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
			Call xParameterList.AddVarchar(xKSyokuzai(0,xIdx), 13)		'食材CD
			if agstrTenpoCd="" or agstrTenpoCd="0" then
				xSql = xSql & " INNER JOIN (SELECT * FROM VM_企業業態食材 WHERE 企業CD=?"
				Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
				if agstrGyotaiCd<>"0" then
					xSql = xSql & "  AND 業態CD=?"
					Call xParameterList.AddNumeric(agstrGyotaiCd, 4, 0)		'業態CD
				end if
				xSql = xSql & ") WK_食材"
			else
				xSql = xSql & " INNER JOIN (SELECT * FROM VM_企業店舗食材 WHERE 企業CD=? AND 店舗CD=?) WK_食材"
				Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
				Call xParameterList.AddNumeric(agstrTenpoCd, 4, 0)			'店舗CD
			end if
			xSql = xSql & "  ON WK_ﾒｲﾝ.企業CD=WK_食材.企業CD"
			xSql = xSql & " AND WK_ﾒｲﾝ.企業食材CD=WK_食材.企業食材CD"
			xSql = xSql & " ORDER BY WK_ﾒｲﾝ.優先順位"
			
			select case cfMkArraySearchData_Param(xSql,xParameterList,xTemp, xUpdSyokuzai,"afGetSyokuzaiData(attache_syohininfo_download.asp)", apstrLogName, apblnConst_DebugMode)
			case SQL_NG
			'Dbエラー時処理
				call asDisplayMsg(99)
				exit Function
			case SQL_SUCCESS
				
				Set xParameterList = New ParameterList
				
				xSql = "UPDATE WM_商品ﾚｼﾋﾟ原価表 SET"
				if xUpdSyokuzai(0,0) = "0" then
					xSql = xSql & " 単価=?"
					Call xParameterList.AddMoney(xUpdSyokuzai(1,0))
				else
					xSql = xSql & " 単価=?"
					Call xParameterList.AddMoney(xUpdSyokuzai(1,0)/xUpdSyokuzai(0,0))
				end if
				xSql = xSql & " ,特定食材CD=?"
				Call xParameterList.AddVarchar(xUpdSyokuzai(3,0), 13)				'特定食材CD
				xSql = xSql & ",特定食材名=?"
				Call xParameterList.AddVarchar(xUpdSyokuzai(4,0), 50)				'特定食材名
				xSql = xSql & " WHERE SESSIONID=?" 
				Call xParameterList.AddVarchar(agstrSessionID, 20)					'ｾｯｼｮﾝID
				xSql = xSql & " AND 作成日時=?" 
				Call xParameterList.AddVarchar(agstrDateTime, 19)					'作成日時
				xSql = xSql & " AND 基本食材CD=?" 
				Call xParameterList.AddVarchar(xKSyokuzai(0,xIdx), 13)				'基本食材CD
				
				If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afGetSyokuzaiData(attache_syohininfo_download.asp):UPDATE WM_商品ﾚｼﾋﾟ原価表", apstrLogName, apblnConst_DebugMode)) Then
					Set xParameterList = Nothing
					call asDisplayMsg(99)
					Exit Function
				end if
				
			end select
				
		next
	end select
	
	'返り値設定
	afGetSyokuzaiData = true

end function
%>


<%
Function afUpdateKeyItem()
'************************************************************************
'*  関数名      : function afUpdateKeyItem()
'*  版数        : 002
'*  機能概要    : 関連付けｷｰ項目UPDATE
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : レシピマスタ
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xResult
	Dim xData()
	Dim xTemp
	Dim xIdx
	Dim xParameterList
	Dim xCnt


	'初期化
	afUpdateKeyItem = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "UPDATE WM_商品ﾚｼﾋﾟ原価表 "
	xSql = xSql & "   SET 業者CD = WK_関連.業者CD"
	xSql = xSql & "     , メーカーコード = WK_関連.メーカーコード"
	xSql = xSql & "     , メーカープライベートコード = WK_関連.メーカープライベートコード"
	xSql = xSql & "     , 共通商品コード = WK_関連.共通商品コード"
	xSql = xSql & "     , 自社登録フラグ = WK_関連.自社フラグ "
	xSql = xSql & "  FROM WM_商品ﾚｼﾋﾟ原価表"
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               TBL_企業食材.企業食材CD"
	xSql = xSql & "             , IsNull(M_商品関連_企業.変換業者CD, M_商品関連.変換業者CD) AS 業者CD"
	xSql = xSql & "             , IsNull(M_商品関連_企業.メーカーコード, M_商品関連.メーカーコード) AS メーカーコード"
	xSql = xSql & "             , IsNull(M_商品関連_企業.メーカープライベートコード, M_商品関連.メーカープライベートコード) AS メーカープライベートコード"
	xSql = xSql & "             , IsNull(M_商品関連_企業.共通商品コード, M_商品関連.共通商品コード) AS 共通商品コード"
	xSql = xSql & "             , CASE WHEN M_商品関連_企業.業者CD Is Not Null AND M_商品関連_企業.TBLFLG = 1"
	xSql = xSql & "                    THEN 1 ELSE 0 END AS 自社フラグ "
	xSql = xSql & "          FROM ("
	If agstrTenpoCd <> "" and agstrTenpoCd<>"0" Then
		'店舗選択時
		xSql = xSql & "SELECT VM_企業店舗食材.企業CD"
		xSql = xSql & "     , VM_企業店舗食材.業者食材CD"
		xSql = xSql & "     , VM_企業店舗食材.仕入先CD"
		xSql = xSql & "     , VM_企業店舗食材.企業食材CD"
		xSql = xSql & "  FROM VM_企業店舗食材 "
		xSql = xSql & " WHERE VM_企業店舗食材.店舗CD = ?"
		xSql = xSql & "   AND VM_企業店舗食材.企業CD = ?"
		Call xParameterList.AddNumeric(agstrTenpoCd, 4, 0)			'店舗CD
		Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
	Else
		'業態選択時
		xSql = xSql & "SELECT VM_企業業態食材.企業CD"
		xSql = xSql & "     , VM_企業業態食材.業者食材CD"
		xSql = xSql & "     , VM_企業業態食材.仕入先CD"
		xSql = xSql & "     , VM_企業業態食材.企業食材CD"
		xSql = xSql & "  FROM VM_企業業態食材 "
		If cint(agstrRecipeKbn) = P_CON_RECIPEKBN_KIGYO Then
			'企業選択時
			xSql = xSql & " WHERE VM_企業業態食材.企業CD = " & Session("wk_ComCD") 
			Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
		Else
			'その他選択時
			xSql = xSql & " WHERE VM_企業業態食材.業態CD = ?"
			xSql = xSql & "   AND VM_企業業態食材.企業CD = ?"
			Call xParameterList.AddNumeric(agstrGyotaiCd, 4, 0)			'業態CD
			Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
		End If
	End If
	xSql = xSql & "               ) TBL_企業食材"
	xSql = xSql & "          LEFT JOIN "
	xSql = xSql & "               (SELECT " & Session("wk_ComCD") & " AS 企業CD"
	xSql = xSql & "                     , M_FDB商品関連.業者CD"
	xSql = xSql & "                     , M_FDB商品関連.業者食材CD"
	xSql = xSql & "                     , CASE WHEN M_FDB商品関連.FDBFLG = 0"
	xSql = xSql & "                            THEN M_FDB商品関連.業者CD "
	xSql = xSql & "                            ELSE 0 END AS 変換業者CD"
	xSql = xSql & "                     , M_FDB商品関連.メーカーコード"
	xSql = xSql & "                     , M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "                     , M_FDB商品関連.共通商品コード"
	xSql = xSql & "                  FROM M_FDB商品関連 WITH(NOLOCK)"
	xSql = xSql & "                 WHERE EXISTS"
	xSql = xSql & "                       (SELECT *"
	xSql = xSql & "                          FROM M_FDB商品関連 WK_TBL WITH(NOLOCK)"
	xSql = xSql & "                         WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
	xSql = xSql & "                           AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql & "                           AND (   WK_TBL.企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
	xSql = xSql & "                                OR WK_TBL.企業CD = 0"
	xSql = xSql & "                               )"
	xSql = xSql & "                        HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "                       )"
	xSql = xSql & "               ) M_商品関連"
	xSql = xSql & "            ON TBL_企業食材.企業CD     = M_商品関連.企業CD"
	xSql = xSql & "           AND TBL_企業食材.業者食材CD = M_商品関連.業者食材CD"
	xSql = xSql & "           AND TBL_企業食材.仕入先CD   = M_商品関連.業者CD "
	xSql = xSql & "          LEFT JOIN "
	xSql = xSql & "               (SELECT " & Session("wk_ComCD") & " AS 企業CD"
	xSql = xSql & "                     , M_FDB商品関連.業者CD"
	xSql = xSql & "                     , CASE WHEN M_FDB商品関連.FDBFLG <> 0"
	xSql = xSql & "                            THEN 0"
	xSql = xSql & "                            ELSE CASE WHEN M_FDB商品関連.TBLFLG = 1"
	xSql = xSql & "                                      THEN M_FDB商品関連.企業CD "
	xSql = xSql & "                                      ELSE M_FDB商品関連.業者CD "
	xSql = xSql & "                                  END"
	xSql = xSql & "                        END AS 変換業者CD"
	xSql = xSql & "                     , M_FDB商品関連.業者食材CD"
	xSql = xSql & "                     , M_FDB商品関連.メーカーコード"
	xSql = xSql & "                     , M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "                     , M_FDB商品関連.共通商品コード"
	xSql = xSql & "                     , M_FDB商品関連.TBLFLG"
	xSql = xSql & "                  FROM M_FDB商品関連_企業 M_FDB商品関連 WITH(NOLOCK)"
	xSql = xSql & "                 WHERE EXISTS"
	xSql = xSql & "                       (SELECT *"
	xSql = xSql & "                          FROM M_FDB商品関連_企業 WK_TBL WITH(NOLOCK)"
	xSql = xSql & "                         WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
	xSql = xSql & "                           AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql & "                           AND (   WK_TBL.企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
	xSql = xSql & "                                OR WK_TBL.企業CD = 0"
	xSql = xSql & "                               )"
	xSql = xSql & "                        HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "                       )"
	xSql = xSql & "               ) M_商品関連_企業"
	xSql = xSql & "            ON TBL_企業食材.企業CD     = M_商品関連_企業.企業CD" 
	xSql = xSql & "           AND TBL_企業食材.業者食材CD = M_商品関連_企業.業者食材CD"
	xSql = xSql & "           AND TBL_企業食材.仕入先CD   = M_商品関連_企業.業者CD"
	xSql = xSql & "       ) WK_関連"
	xSql = xSql & "    ON WM_商品ﾚｼﾋﾟ原価表.特定食材CD = WK_関連.企業食材CD"
	'WHERE句
	xSql = xSql & " WHERE SESSIONID = ?"
	Call xParameterList.AddVarchar(SESSION.SessionID, 20)	'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時=?" 
	Call xParameterList.AddVarchar(agstrDateTime, 19)	'作成日時
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdateKeyItem(attache_syohininfo_download.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		call asDisplayMsg(99)
		Exit Function
	end if
	
	'戻り値設定
	afUpdateKeyItem = True
	
End Function
%>

<%
Function afCSVDL()
'************************************************************************
'*  関数名      : Function afCSVDL()
'*  版数        : 001
'*  機能概要    : EXCELファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	Dim FileNm
	Dim objBASP
	Dim Buffer
	Dim FSO				'FileSystemObject

	ReadDirectory = Request("hidOutPutPath")
	FileNm = Request("hidOutPutFile")

	Set FSO = CreateObject("Scripting.FileSystemObject")
	If not FSO.FileExists(ReadDirectory & FileNm) Then
		afCSVDL = False
		Call asDisplayMsg(6)
		Exit Function
	End If
	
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
	Response.AddHeader "content-disposition", "inline;filename=商品ﾚｼﾋﾟ原価表.xls"
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm

	Set objBASP = Nothing
	Response.Flush 
	
	Set FSO = Nothing
	Response.Clear 
	'Response.Buffer = False
	
	afCSVDL = True
	
End Function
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
'*  更新履歴  : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim apstrMsg	'ﾒｯｾｰｼﾞ
	Dim xBaseDate
	
	Dim xTemplateID
	
	'テンプレートIDの設定
	xTemplateID = FILE_TEMPLATE_ID

	Select Case apintMsgCd
	Case P_CON_SHORI_MODE_SYOHIN_INFO_DOWNLOAD
		apstrMsg = "処理中です"
	Case 4
		apstrMsg = "ファイルダウンロードに失敗しました"	
	Case 6
		apstrMsg = "ファイルがありません"
	Case 996
		apstrMsg = "該当食材がありません"
	Case 997
		apstrMsg = "EXCEL出力に失敗しました"
	Case 998
		apstrMsg = "FDB商品情報の取得に失敗しました"
	Case 999
		apstrMsg = "メニューの展開に失敗しました"
	Case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	Case 100
		apstrMsg = "正常に終了しました"	
	End Select	
	
	If CStr(agPhase) = P_CON_SHORI_MODE_SYOHIN_INFO_DOWNLOAD Then 
		agstrOutPutPath = replace(RPT_OUTPUT_PATH,"\","\\") & "\\"         '出力ファイルパス
		agstrOutPutFile = "recipecost" & agstrSessionID                    '出力ファイル名
		agstrOutPutFile = agstrOutPutFile & replace(replace(replace(agstrDateTime," ",""),"/",""),":","") & ".xls"
	
		xExe = replace(SERVER_EXEPATH_FDB,"\","\\") & "BatchFdb\\batchfdbrecipecost.bat" 
		xExe = xExe  & " " & agstrSessionID
		xExe = xExe  & " " & replace(agstrDateTime," ","-")
		xExe = xExe  & " " & agstrOutPutPath & agstrOutPutFile

%>
<body onLoad="asShoriWindowOpen(<%=xTemplateID%>);" onunload="asWindowChk();">
	<%Else%>
<body onload="<%If CStr(agPhase) = "100" Then%>frmDownLoad.submit();<%End If%>" onunload="asWindowChk();">
	<%End If %>
	<form name="frmResult" action="attache_syohininfo_download.asp" method="post" target="_self">

<table height="70%" width="95%">
<tr>
	<td align="center" style="font-size: 10pt;font-family: 'ＭＳ Ｐゴシック'">
		<font color="red"><strong>
			<%=apstrMsg%>
		<br></strong></font>
	</td>
</tr>
</table>
	<input type="hidden" name="hidPhase" 		value="0">
	<input type="hidden" name="hidSessionID" 	value="<%=agstrSessionID%>">
	<input type="hidden" name="hidDateTime" 	value="<%=agstrDateTime%>">
	<input type="hidden" name="hidExe" 			value="<%=xExe%>">
	<input type="hidden" name="hidStyle" 		value="<%=MASTER_STYLESHEET%>">
	<input type="hidden" name="hidOutPutPath" 	value="<%=agstrOutPutPath%>">
	<input type="hidden" name="hidOutPutFile" 	value="<%=agstrOutPutFile%>">
	<input type="hidden" name="hidLogName"    	value="<%=apstrLogName%>">
	<input type="hidden" name="hidTemplate" 	value>
	</form>
	<form action="attache_syohininfo_download.asp" method="POST" name="frmDownLoad" target="_self">
		<input type="hidden" name="hidOutPutPath" value="<%=replace(agstrOutPutPath,"\\","\")%>">
		<input type="hidden" name="hidOutPutFile" value="<%=agstrOutPutFile%>">
		<input type="hidden" name="hidLogName"    value="<%=apstrLogName%>">
		<input type="hidden" name="hidPhase" 	  value="200">
	</form>
</body>
	
</html>
<% 
End sub
%>