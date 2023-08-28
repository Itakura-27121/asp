<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'*              : 2009/04/14 Ver 9.4.14 商品情報検索追加、半製品情報表示対応  by 鈴木
'*              : 2010/01/13 Ver 10.1.13 CSVﾌｧｲﾙ出力対応 by 池松
'*              : Rev 14.7.18   No.14_004 食の安心情報 レシピ展開処理追加 by 吉村
'*              : Rev 15.5.28   起動ﾊﾞｯﾁ処理変更(ﾚｼﾋﾟ展開SQL変更)対応 by 田中
'*				: Rev 15.8.3	業態検索追加 by 末永
'*				: Rev 21.3.31 【保守対応】No.237 食の安心メニュー別商品情報新メニュー部門対応(help-6571) 西野	
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<BASE target="_top">
</HEAD>
<%
	Call csFixKeyCookie
%>
<SCRIPT language="JavaScript">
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

function asShoriWindowOpen(xValue, xKigyoFlg){
	var xExe;
		
	xExe = frmResult.hidExe.value + " " + xValue + " " + xKigyoFlg;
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

	subWin = window.open(url,'subWindowKikaku',option)

}
function csExecute(xFlg){

	document.frmResult.hidPhase.value=xFlg;
	document.frmResult.submit();
		
}
//-->
</SCRIPT>

<%
	'■定数
	Const P_CON_SERCH_KBN_HIN_NM         = 1	'商品名称
	Const P_CON_SERCH_KBN_MAKER_NM       = 2	'メーカー名称
	Const P_CON_SERCH_KBN_JICFS_CTG      = 3	'JICFSカテゴリ
	Const P_CON_SERCH_KBN_ALRG_TYPE      = 4	'アレルゲン検索条件
	Const P_CON_SERCH_KBN_ALRG_CHK       = 5	'アレルゲンチェック
	Const P_CON_SERCH_KBN_CNTRY_SRC      = 6	'原産国（検索）
	Const P_CON_SERCH_KBN_CNTRY_TXT      = 7	'原産国（入力）
	Const P_CON_SERCH_KBN_CNTRY_KBN      = 8	'原産国（区分）
	Const P_CON_SERCH_KBN_SRCE           = 9	'原材料
	Const P_CON_SERCH_KBN_SRCE_CON       = 10	'原材料(複数入力時検索条件)
	Const P_CON_SERCH_KBN_SRCE_CNTRY     = 11	'原材料原産地
	Const P_CON_SERCH_KBN_SRCE_CNTRY_CON = 12	'原材料原産地(複数入力時検索条件)
	Const P_CON_SERCH_KBN_GENE           = 13	'主原料の遺伝子組替区分
	Const P_CON_SERCH_KBN_HALF_SEIHIN    = 14	'半製品情報表示
	Const P_CON_SEARCH_KBN_ALRG_CONT     = 15   'アレルゲンコンタミ注意喚起
	Const P_CON_SEARCH_KBN_NO_OPEN       = 16   '非公開項目

	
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
	
	'主処理
	Call Main()
	
	'データベース接続解除
	Call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引数取得
	agPhase        = Request("hidPhase")
	agintKigyoCd   = Session("wk_ComCd")    'ログイン企業CD
	agintTenpoCd   = Session("wk_BrcCD")	'ログイン店舗CD
	agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	agstrDateTime  = cfSetDatetime			'現在日時
	
	'データベース接続
    If Not cfConnectDatabase() Then
		Call asDisplayMsg(99)
		Exit Sub
    End If
    
    '店舗検索ウィンドウ
    Call csOpenTenpoSubWin()
    
	
	Select Case CStr(agPhase)
		Case "1","2" 'Excel出力ボタンクリック時
			'対象ﾒﾆｭｰ情報取得(WK登録)
			If Not(afTaishoMenuData()) Then Exit Sub
		Case "100"
			agstrOutPutPath = Request("hidOutPutPath")
			agstrOutPutFile = Request("hidOutPutFile")
	End Select
	
	asDisplayMsg(agPhase)
		
end Sub
%>
<%
Function afTaishoMenuData()
'************************************************************************
'*  関数名      : afTaishoMenuData
'*  機能概要    : 対象ﾒﾆｭｰ情報取得(WK登録)
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/11 Ver 001 新規登録 by M.Iiduka
'*              : 2009/04/14 Ver 9.4.14 商品情報検索追加、半製品情報表示対応  by 鈴木
'*              : 2009/11/16 Ver 9.11.13 ｱﾚﾙｹﾞﾝｺﾝﾀﾐ喚起表示対応  by 池松
'*              : 2010/01/13 Ver 10.1.13 CSVﾌｧｲﾙ出力対応 by 池松
'*              : 2012/06/14 Rev 12.6.14 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 14.7.18   No.14_004 食の安心情報 レシピ展開処理追加 by 吉村
'*              : Rev 15.5.28   起動ﾊﾞｯﾁ処理変更(ﾚｼﾋﾟ展開SQL変更)対応 by 田中
'*				: Rev 15.8.3	業態検索追加 by 末永
'*				: Rev 21.3.31 【保守対応】No.237 食の安心メニュー別商品情報新メニュー部門対応(help-6571) 西野	
'************************************************************************
	Dim xBaseDate
	Dim xRecipeDLLObj
	Dim xSqlPrev
	Dim xIdx
	Dim xStrTemp
	Dim strArrData
	Dim xData()
	Dim xTemp
	Dim xResult

	afTaishoMenuData = false
	
On Error Resume Next
	
	xBaseDate = Request("selDateY") & "/" & Right("00" & Request("selDateM"),2) & "/" & Right("00" & Request("selDateD"),2)
	'◆対象ﾒﾆｭｰ情報取得
	xSql = ""
	if agPhase = "1" then
		xSql = xSql & "INSERT INTO WM_FDBﾒﾆｭｰ別商品情報対象ﾒﾆｭｰ ("
	else
		xSql = xSql & "INSERT INTO WM_FDBﾒﾆｭｰ別商品情報対象ﾒﾆｭｰCSV ("
	end if
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 業態CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	if agPhase = "2" then
		'CSV出力時のみ追加
		xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	end if
	xSql = xSql & "     , ﾒﾆｭｰCD"
	xSql = xSql & "     , 業店区分"
	xSql = xSql & "     , 新旧区分) "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & agstrSessionID & "'"
	xSql = xSql & "     , '" & agstrDateTime & "'"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.業態CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "     , ISNULL(WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD, 0)"

	'CSV出力時のみ追加
	if agPhase = "2" then
		xSql = xSql & "     , ISNULL(WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, 0)"
	end if

	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰCD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.業店区分"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.新旧区分"
	'FROM句
	If Request("rdoHyojiKbn") = "1" Then
		xSql = xSql & " FROM("
		xSql = xSql & " SELECT"
		xSql = xSql & " WK_業態ﾒﾆｭｰ.企業CD"
		xSql = xSql & " ,WK_業態ﾒﾆｭｰ.業態CD"
		xSql = xSql & " ,M_業態.業態名称"
		xSql = xSql & " ,WK_業態ﾒﾆｭｰ.地区CD"
		xSql = xSql & " ,WK_業態ﾒﾆｭｰ.店舗CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & " ,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xSql = xSql & " ,WK_業態ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
		xSql = xSql & " ,ﾒﾆｭｰCD"
		xSql = xSql & " ,ﾒﾆｭｰ名称"
		xSql = xSql & " ,売価"
		xSql = xSql & " ,原価"
		xSql = xSql & " ,ﾒﾆｭｰ開始日"
		xSql = xSql & " ,ﾒﾆｭｰ終了日"
		xSql = xSql & " ,新旧区分"
		xSql = xSql & " ,0 業店区分"

		xSql = xSql & " FROM ("
		'--旧ﾒﾆｭｰ
		xSql = xSql & " SELECT"
		xSql = xSql & " M_ﾒﾆｭｰ.企業CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.業態CD"
		xSql = xSql & " ,M_地区.地区CD"
		xSql = xSql & " ,0 AS 店舗CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.ﾒﾆｭｰ名称"
		xSql = xSql & " ,M_ﾒﾆｭｰ.売価"
		xSql = xSql & " ,M_ﾒﾆｭｰ.原価"
		xSql = xSql & " ,M_ﾒﾆｭｰ.予約日 ﾒﾆｭｰ開始日"
		xSql = xSql & " ,CASE WHEN M_ﾒﾆｭｰ.新予約日<>'9999/99/99' THEN CONVERT(VARCHAR,DATEADD(d,-1,M_ﾒﾆｭｰ.新予約日),111) ELSE M_ﾒﾆｭｰ.終了日 END ﾒﾆｭｰ終了日"
		xSql = xSql & " ,1 新旧区分"
		xSql = xSql & " FROM M_ﾒﾆｭｰ"
		xSql = xSql & " INNER JOIN M_地区"
		xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_地区.企業CD"
	
		'--新ﾒﾆｭｰ
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT"
		xSql = xSql & " M_ﾒﾆｭｰ.企業CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.業態CD"
		xSql = xSql & " ,M_地区.地区CD"
		xSql = xSql & " ,0 AS 店舗CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xSql = xSql & " ,M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称"
		xSql = xSql & " ,M_ﾒﾆｭｰ.新売価"
		xSql = xSql & " ,M_ﾒﾆｭｰ.新原価"
		xSql = xSql & " ,M_ﾒﾆｭｰ.新予約日"
		xSql = xSql & " ,M_ﾒﾆｭｰ.終了日"
		xSql = xSql & " ,2 新旧区分"
		xSql = xSql & " FROM M_ﾒﾆｭｰ"
		xSql = xSql & " INNER JOIN M_地区"
		xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_地区.企業CD"

		xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門"
		xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_ﾒﾆｭｰ部門.企業CD"
		xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_ﾒﾆｭｰ部門.業態CD"
		xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
		xSql = xSql & " ON M_ﾒﾆｭｰ部門.企業CD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD"
		xSql = xSql & " AND M_ﾒﾆｭｰ部門.業態CD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD"
		xSql = xSql & " AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & " WHERE M_ﾒﾆｭｰ.新予約日<>'9999/99/99') WK_業態ﾒﾆｭｰ"
		'--JOIN句
		xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門"
		xSql = xSql & " ON WK_業態ﾒﾆｭｰ.企業CD=M_ﾒﾆｭｰ部門.企業CD"
		xSql = xSql & " AND WK_業態ﾒﾆｭｰ.業態CD=M_ﾒﾆｭｰ部門.業態CD"
		xSql = xSql & " AND WK_業態ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
		xSql = xSql & " ON M_ﾒﾆｭｰ部門.企業CD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD"
		xSql = xSql & " AND M_ﾒﾆｭｰ部門.業態CD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD"
		xSql = xSql & " AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & " LEFT JOIN M_業態"
		xSql = xSql & " ON WK_業態ﾒﾆｭｰ.企業CD=M_業態.企業CD"
		xSql = xSql & " AND WK_業態ﾒﾆｭｰ.業態CD=M_業態.業態CD"
		xSql = xSql & " LEFT JOIN M_地区"
		xSql = xSql & " ON WK_業態ﾒﾆｭｰ.企業CD=M_地区.企業CD"
		xSql = xSql & " AND WK_業態ﾒﾆｭｰ.地区CD=M_地区.地区CD"
		xSql = xSql & ") WK_ﾒﾆｭｰ"
	Else
		xSql = xSql & "  FROM VM_店舗使用ﾒﾆｭｰ WK_ﾒﾆｭｰ "
	End If
	If Left(Request("txtMenuBunrui1"), 8) <> "NOSELECT" Then
		'メニュー分類１に選択値がある場合
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "        WHERE ﾒﾆｭｰ分類区分 = 1"
		xSql = xSql & "          AND Key区分      = 0"
		xSql = xSql & "      ) M_ﾒﾆｭｰ分類1_業態 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD   = M_ﾒﾆｭｰ分類1_業態.企業CD"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.業店区分 = M_ﾒﾆｭｰ分類1_業態.Key区分"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.業態CD   = M_ﾒﾆｭｰ分類1_業態.KeyCd"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD   = M_ﾒﾆｭｰ分類1_業態.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "        WHERE ﾒﾆｭｰ分類区分 = 1"
		xSql = xSql & "          AND Key区分      = 1"
		xSql = xSql & "      ) M_ﾒﾆｭｰ分類1_店舗 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD   = M_ﾒﾆｭｰ分類1_店舗.企業CD"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.業店区分 = M_ﾒﾆｭｰ分類1_店舗.Key区分"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.店舗CD   = M_ﾒﾆｭｰ分類1_店舗.KeyCd"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD   = M_ﾒﾆｭｰ分類1_店舗.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "        WHERE ﾒﾆｭｰ分類区分 = 1"
		xSql = xSql & "          AND Key区分      = 2"
		xSql = xSql & "      ) M_ﾒﾆｭｰ分類1_共通 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD   = M_ﾒﾆｭｰ分類1_共通.企業CD"
		xSql = xSql & "  AND CASE WHEN WK_ﾒﾆｭｰ.業店区分 = 0"
		xSql = xSql & "           THEN WK_ﾒﾆｭｰ.業態CD"
		xSql = xSql & "           ELSE WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "       END = M_ﾒﾆｭｰ分類1_共通.KeyCd"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD   = M_ﾒﾆｭｰ分類1_共通.ﾒﾆｭｰCD"
	End If
	If Left(Request("txtMenuBunrui2"),8) <> "NOSELECT" Then
		'メニュー分類２に選択値がある場合
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "        WHERE ﾒﾆｭｰ分類区分 = 2"
		xSql = xSql & "          AND Key区分      = 0"
		xSql = xSql & "      ) M_ﾒﾆｭｰ分類2_業態 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD   = M_ﾒﾆｭｰ分類2_業態.企業CD"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.業店区分 = M_ﾒﾆｭｰ分類2_業態.Key区分"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.業態CD   = M_ﾒﾆｭｰ分類2_業態.KeyCd"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD   = M_ﾒﾆｭｰ分類2_業態.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "        WHERE ﾒﾆｭｰ分類区分 = 2"
		xSql = xSql & "          AND Key区分      = 1"
		xSql = xSql & "      ) M_ﾒﾆｭｰ分類2_店舗 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD   = M_ﾒﾆｭｰ分類2_店舗.企業CD"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.業店区分 = M_ﾒﾆｭｰ分類2_店舗.Key区分"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.店舗CD   = M_ﾒﾆｭｰ分類2_店舗.KeyCd"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD   = M_ﾒﾆｭｰ分類2_店舗.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "        WHERE ﾒﾆｭｰ分類区分 = 2"
		xSql = xSql & "          AND Key区分      = 2"
		xSql = xSql & "      ) M_ﾒﾆｭｰ分類2_共通 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD   = M_ﾒﾆｭｰ分類2_共通.企業CD"
		xSql = xSql & "  AND CASE WHEN WK_ﾒﾆｭｰ.業店区分 = 0"
		xSql = xSql & "           THEN WK_ﾒﾆｭｰ.業態CD"
		xSql = xSql & "           ELSE WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "       END = M_ﾒﾆｭｰ分類2_共通.KeyCd"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD   = M_ﾒﾆｭｰ分類2_共通.ﾒﾆｭｰCD"

	End If
	xSql = xSql & " WHERE WK_ﾒﾆｭｰ.企業CD      =  " & agintKigyoCd 

	If Request("rdoHyojiKbn") = "1" Then
		xSql = xSql & "   AND WK_ﾒﾆｭｰ.業態CD      =  " & Request("txtGyotai")
	Else
		xSql = xSql & "   AND WK_ﾒﾆｭｰ.店舗CD      =  " & Request("txtTenpo")
		xSql = xSql & "   AND WK_ﾒﾆｭｰ.業態CD IS NOT NULL"
	End If
	'メニューグループ
	If Left(Request("txtMenuGroup"),8) <> "NOSELECT" Then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IN (" & Request("txtMenuGroup") & ")"
	End If
	'メニュー部門
	If Left(Request("txtMenuBumon"),8) <> "NOSELECT" Then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD IN (" & Request("txtMenuBumon") & ")"
	End If
	'メニュー分類１
	If Left(Request("txtMenuBunrui1"),8) <> "NOSELECT" Then
		xSql = xSql & " AND (   M_ﾒﾆｭｰ分類1_業態.ﾒﾆｭｰ分類CD IN (" & Request("txtMenuBunrui1") & ")"
		xSql = xSql & "      OR M_ﾒﾆｭｰ分類1_店舗.ﾒﾆｭｰ分類CD IN (" & Request("txtMenuBunrui1") & ")"
		xSql = xSql & "      OR M_ﾒﾆｭｰ分類1_共通.ﾒﾆｭｰ分類CD IN (" & Request("txtMenuBunrui1") & ")"
		xSql = xSql & "     )"
	End If
	'メニュー分類２
	If Left(Request("txtMenuBunrui2"),8) <> "NOSELECT" Then
		xSql = xSql & " AND (   M_ﾒﾆｭｰ分類2_業態.ﾒﾆｭｰ分類CD IN (" & Request("txtMenuBunrui2") & ")"
		xSql = xSql & "      OR M_ﾒﾆｭｰ分類2_店舗.ﾒﾆｭｰ分類CD IN (" & Request("txtMenuBunrui2") & ")"
		xSql = xSql & "      OR M_ﾒﾆｭｰ分類2_共通.ﾒﾆｭｰ分類CD IN (" & Request("txtMenuBunrui2") & ")"
		xSql = xSql & "     )"
	End If
	'メニューコード(From)
	If Request("txtMenuCdFrom") <> "" Then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD >='" & Request("txtMenuCdFrom") & "'"
	End If
	'メニューコード(To)
	If Request("txtMenuCdTo") <> "" Then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰCD <='" & Request("txtMenuCdTo") & "'"
	End If
	'メニュー名称(To)
	If Request("txtMenuName") <> "" Then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ名称 like '%" & Request("txtMenuName") & "%'"
	End If
	'基準日
	xSql = xSql & "   AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ開始日 <= '" & xBaseDate & "'"
	xSql = xSql & "   AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ終了日 >= '" & xBaseDate & "'"

	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afTaishoMenuData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'◆商品情報検索条件の各値をワークに保存
	
	'SQLの前半部分を作成
	xSqlPrev = ""
	xSqlPrev = xSqlPrev & "INSERT INTO WM_FDBﾒﾆｭｰ別商品情報検索条件 ("
	xSqlPrev = xSqlPrev & "       SESSIONID"
	xSqlPrev = xSqlPrev & "     , 作成日時"
	xSqlPrev = xSqlPrev & "     , 検索条件区分"
	xSqlPrev = xSqlPrev & "     , 入力値"
	xSqlPrev = xSqlPrev & ") VALUES ("
	xSqlPrev = xSqlPrev & "       '" & agstrSessionID & "'"
	xSqlPrev = xSqlPrev & "     , '" & agstrDateTime & "'"
	'======= 商品名称 ======
	If Request("txtShohinName") <> "" Then
		'未入力ではない場合
		xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_HIN_NM
		xSql = xSql     & ",'" & Request("txtShohinName") & "') "
		'SQL実行
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
			Call asDisplayMsg(99)
			Exit Function
		End If
	End If
	'======= メーカー名称 ======
	If Left(Request("selMakerName"),8) <> "NOSELECT" Then
		'未選択ではない場合
		strArrData = split(Request("hidMakerName"), ",")
		For xIdx = 0 To UBound(strArrData)
			xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_MAKER_NM
			xSql = xSql     & ",'" & strArrData(xIdx) & "') "
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
		Next
	End If
	'======= JICFSカテゴリ ======
	If Left(Request("selJICFS"),8) <> "NOSELECT" Then
		'未選択ではない場合
		strArrData = split(Request("hidJICFS"), ",")
		For xIdx = 0 To UBound(strArrData)
			xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_JICFS_CTG
			xSql = xSql     & ",'" & strArrData(xIdx) & "') "
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
		Next
	End If
	'======= アレルゲン検索条件・チェック ======
	xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_ALRG_TYPE
	xSql = xSql     & ",'" & Request("selAllergen") & "') "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	'======= アレルゲンチェック ======
	strArrData = split(Request("checkAllergen"), ",")
	If Ubound(strArrData) >= 0 Then
		'チェックがある場合
		For xIdx = 0 To UBound(strArrData)
			xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_ALRG_CHK
			xSql = xSql     & ",'" & strArrData(xIdx) & "') "
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
		Next
	End If
	'======= 原産国（検索） ======
	xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_CNTRY_SRC
	xSql = xSql     & ",'" & Request("selGensanCu") & "') "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	'======= 原産国（入力） ======
	If Request("txtGensanCu") <> "" Then
		'未入力ではない場合
		xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_CNTRY_TXT
		xSql = xSql     & ",'" & Request("txtGensanCu") & "') "
		'SQL実行
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
			Call asDisplayMsg(99)
			Exit Function
		End If
	End If
	'======= 原産国（区分） ======
	If Request("chkGensanCu") = "on" Then
		'『含まない』にチェック有の場合
		xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_CNTRY_KBN
		xSql = xSql     & ",1) "
	Else
		'チェック無しの場合
		xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_CNTRY_KBN
		xSql = xSql     & ",0) "
	End If
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	'======= 原材料 ======
	If Request("txtGenzairyo") <> "" Then
		'未入力ではない場合、入力あいまい検索文字列の半角・全角スペースを区切り文字に置換
		xStrTemp = Request("txtGenzairyo")
		xStrTemp = replace(xStrTemp," ", ",")		'半角スペース → 『,』
		xStrTemp = replace(xStrTemp,"　", ",")	'全角スペース → 『,』
		strArrData = split(xStrTemp, ",")
		For xIdx = 0 To UBound(strArrData)
			'同一値挿入によるキー違反エラーを防ぐため、まずDELETEを行う
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM WM_FDBﾒﾆｭｰ別商品情報検索条件"
			xSql = xSql & " WHERE SESSIONID    = '" & agstrSessionID & "'"
			xSql = xSql & "   AND 作成日時     = '" & agstrDateTime & "'"
			xSql = xSql & "   AND 検索条件区分 =  " & P_CON_SERCH_KBN_SRCE
			xSql = xSql & "   AND 入力値       = '" & strArrData(xIdx) & "'"
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
			'データ挿入を行う
			xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_SRCE
			xSql = xSql     & ",'" & strArrData(xIdx) & "') "
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
		Next
	End If
	'======= 原産国(複数入力時検索条件) ======
	xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_SRCE_CON
	xSql = xSql     & ",'" & Request("rdoGenzairyo") & "') "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	'======= 原材料原産地 ======
	If Request("txtGenzairyoGensanCu") <> "" Then
		'未入力ではない場合、入力あいまい検索文字列の半角・全角スペースを区切り文字に置換
		xStrTemp = Request("txtGenzairyoGensanCu")
		xStrTemp = replace(xStrTemp," ", ",")		'半角スペース → 『,』
		xStrTemp = replace(xStrTemp,"　", ",")	'全角スペース → 『,』
		strArrData = split(xStrTemp, ",")
		For xIdx = 0 To UBound(strArrData)
			'同一値挿入によるキー違反エラーを防ぐため、まずDELETEを行う
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM WM_FDBﾒﾆｭｰ別商品情報検索条件"
			xSql = xSql & " WHERE SESSIONID    = '" & agstrSessionID & "'"
			xSql = xSql & "   AND 作成日時     = '" & agstrDateTime & "'"
			xSql = xSql & "   AND 検索条件区分 =  " & P_CON_SERCH_KBN_SRCE_CNTRY
			xSql = xSql & "   AND 入力値       = '" & strArrData(xIdx) & "'"
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
			'データ挿入を行う
			xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_SRCE_CNTRY
			xSql = xSql     & ",'" & strArrData(xIdx) & "') "
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
				Call asDisplayMsg(99)
				Exit Function
			End If
		Next
	End If
	'======= 原材料原産地(複数入力時検索条件) ======
	xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_SRCE_CNTRY_CON
	xSql = xSql     & ",'" & Request("rdoGenzairyoGensanCu") & "') "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	'======= 主原料の遺伝子組替区分 ======
	xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_GENE
	xSql = xSql     & ",'" & Request("selShgenryo") & "') "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	'======= レシピ展開表示 ======
	xSql = xSqlPrev & ", " & P_CON_SERCH_KBN_HALF_SEIHIN
	xSql = xSql     & ",'" & Request("rdoHanseihin") & "') "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
'---- add-sta 2009/11/16 by y.ikematsu ----
	'======= アレルゲンコンタミ喚起 ======
	If Request("chkAllergenCont") = "ON" Then
		'ｺﾝﾀﾐ喚起にﾁｪｯｸがある場合
		xSql = xSqlPrev & ", " & P_CON_SEARCH_KBN_ALRG_CONT
		xSql = xSql     & ",1) "
	Else
		'チェック無しの場合
		xSql = xSqlPrev & ", " & P_CON_SEARCH_KBN_ALRG_CONT
		xSql = xSql     & ",0) "
	End If
	
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'======= 非公開項目 ======
	'店舗ログイン時のみ、設定する(CON_TENPO)
	
	IF cstr(SESSION("wk_ComType")) = CON_TENPO Then
	
		'非公開項目の取得
		xSql = "SELECT DISTINCT 項目名 FROM M_FDBﾏｽﾀ項目名管理" 
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " M_FDB商品情報条件設定_非公開項目 ON"
		xSql = xSql & " M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = M_FDB商品情報条件設定_非公開項目.ﾏｽﾀ識別CD AND"
		xSql = xSql & " M_FDBﾏｽﾀ項目名管理.項目連番 = M_FDB商品情報条件設定_非公開項目.項目連番"
		xSql = xSql & " WHERE"
		xSql = xSql & " M_FDB商品情報条件設定_非公開項目.企業CD = " & Session("wk_ComCd")
		xSql = xSql & " AND"
		xSql = xSql & " (FC区分 = "
		xSql = xSql & " (SELECT 真FC区分 FROM M_店舗 WHERE "
		xSql = xSql & " 企業CD = " & agintKigyoCd &  " and "
		xSql = xSql & " 店舗CD = " & Request("txtTenpo") 
		xSql = xSql & ") or FC区分=9)"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult 
		case SQL_NG
			call csOutputLogTxt(err.number, "afTaishoMenuData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xData, 2)
				'取得データ登録
				xSql = xSqlPrev & ", " & P_CON_SEARCH_KBN_NO_OPEN
				xSql = xSql     & ",'" & xData(0,xIdx) & "') "
				
				'SQL実行
				objConn.execute xSql
				If err<>0 Then
					Call csOutputLogTxt(Err.Number, "afTaishoMenuData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
					Call asDisplayMsg(99)
					Exit Function
				End If
			next

		end select
	End If
'---- add-end 2009/11/16 by y.ikematsu ----	
	
	
	'◆レシピ展開対象事前登録処理
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[メニューCD]"
	xSql = xSql & ",[メニュー区分]"
	xSql = xSql & ",[事前登録フラグ]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",0 AS [店舗CD]"
	xSql = xSql & ",[ﾒﾆｭｰCD] AS [メニューCD]"
	xSql = xSql & ",0 AS [メニュー区分]"
	xSql = xSql & ",1 AS [事前登録フラグ]"
	if agPhase = "1" then
		xSql = xSql & " FROM [WM_FDBﾒﾆｭｰ別商品情報対象ﾒﾆｭｰ] AS ワークメニュー"
	else
		xSql = xSql & " FROM [WM_FDBﾒﾆｭｰ別商品情報対象ﾒﾆｭｰCSV] AS ワークメニュー"
	end if
	xSql = xSql & " WHERE [SESSIONID] = '" & agstrSessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & agstrDateTime & "'"
	xSql = xSql & " AND [業態CD] > 0"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ]"
	xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = ワークメニュー.[企業CD]"
	xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = ワークメニュー.[業態CD]"
	xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ワークメニュー.[ﾒﾆｭｰCD]"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
	xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = ワークメニュー.[企業CD]"
	xSql = xSql & " AND [TMP_レシピ展開_メニュー].[業態CD] = ワークメニュー.[業態CD]"
	xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = ワークメニュー.[店舗CD]"
	xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = ワークメニュー.[ﾒﾆｭｰCD]"
	xSql = xSql & ")"
	If Request("rdoHyojiKbn") = "2" Then
		xSql = xSql & " "
		xSql = xSql & "UNION"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " [SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",0 AS [業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[ﾒﾆｭｰCD] AS [メニューCD]"
		xSql = xSql & ",0 AS [メニュー区分]"
		xSql = xSql & ",1 AS [事前登録フラグ]"
		if agPhase = "1" then
			xSql = xSql & " FROM [WM_FDBﾒﾆｭｰ別商品情報対象ﾒﾆｭｰ] AS ワークメニュー"
		else
			xSql = xSql & " FROM [WM_FDBﾒﾆｭｰ別商品情報対象ﾒﾆｭｰCSV] AS ワークメニュー"
		end if
		xSql = xSql & " WHERE [SESSIONID] = '" & agstrSessionID & "'"
		xSql = xSql & " AND [作成日時] = '" & agstrDateTime & "'"
		xSql = xSql & " AND [店舗CD] > 0"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ]"
		xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = ワークメニュー.[企業CD]"
		xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = ワークメニュー.[店舗CD]"
		xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ワークメニュー.[ﾒﾆｭｰCD]"
		xSql = xSql & ")"
		xSql = xSql & " AND NOT EXISTS "
		xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー]"
		xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = ワークメニュー.[企業CD]"
		xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = ワークメニュー.[店舗CD]"
		xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = ワークメニュー.[ﾒﾆｭｰCD]"
		xSql = xSql & ")"
	End If
	'INSERT実行
	objConn.EXECUTE xSql, xResult
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afTaishoMenuData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "fmr060")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	If xResult > 0 Then
		'◆メニューレシピ展開(TWP320ﾊﾞｯﾁ起動)
		Dim xExeTwp320
        Dim xWshShell
	    xExeTwp320 = ""
		'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	    xExeTwp320 = xExeTwp320 & SERVER_EXEPATH & "TWP320.exe"
	    xExeTwp320 = xExeTwp320 & " ""ExpandRecipe_Menu"""                      '実行区分文字列
	    xExeTwp320 = xExeTwp320 & " """ & agstrSessionID & """"                 'SessionId
	    xExeTwp320 = xExeTwp320 & " """ & agstrDateTime & """"                  '作成日時
	    xExeTwp320 = xExeTwp320 & " """ & Session("wk_ComCD") & """"            'ｾｯｼｮﾝ情報.企業CD
	    xExeTwp320 = xExeTwp320 & " """""                                       '対象業態CD
	    xExeTwp320 = xExeTwp320 & " """""                                       '対象店舗CD
	    xExeTwp320 = xExeTwp320 & " """""                                       '対象ﾒﾆｭｰCD
	    Call csOutputLogTxt(err.number, "afTaishoMenuData(crw.asp):" & err.Description & "【xExeTwp320】" & xExeTwp320, "Debug", "fmr060")
	    'EXE実行
	    Set xWshShell = Server.CreateObject("WScript.Shell")
	    xWshShell.Run xExeTwp320
	    Set xWshShell = Nothing
	    If err <> 0 Then
		    Call csOutputLogTxt(err.number, "afTaishoMenuData(crw.asp):" & err.Description & "【xExeTwp320】" & xExeTwp320, "Error", "fmr060")
			Call asDisplayMsg(99)
            Exit Function
	    End If
	End If
	
	afTaishoMenuData = True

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
'*  更新履歴      : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'*                : 2010/01/13 Ver 10.1.13 CSVﾌｧｲﾙ出力対応 by 池松
'************************************************************************
	Dim apstrMsg	'ﾒｯｾｰｼﾞ
	Dim xBaseDate

	Select Case apintMsgCd
	Case 1, 2
		apstrMsg = "処理中です"
	Case 4
		apstrMsg = "ファイルダウンロードに失敗しました"	
	Case 6
		apstrMsg = "ファイルがありません"
'---- add-sta (Rev9.1.13) by y.ikematsu ----
	Case 995
		apstrMsg = "CSV出力に失敗しました"
'---- add-end (Rev9.1.13) by y.ikematsu ----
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
	Case 100, 110
		apstrMsg = "正常に終了しました"	
	End Select	
	
	If CStr(agPhase) = "1" or CStr(agPhase) = "2" Then 
	
		If CStr(agPhase) = "1" Then 
			agstrOutPutPath = replace(RPT_OUTPUT_PATH,"\","\\") & "\\"              '出力ファイルパス
			agstrOutPutFile = "commodityresult" & agstrSessionID                    '出力ファイル名
			agstrOutPutFile = agstrOutPutFile & replace(replace(replace(agstrDateTime," ",""),"/",""),":","") & ".xls"
			xBaseDate = Request("selDateY") & "/" & Right("00" & Request("selDateM"),2) & "/" & Right("00" & Request("selDateD"),2)
	
			xExe = replace(SERVER_EXEPATH_FDB,"\","\\") & "BatchFdb\\batchfdbmenucommodity.bat" 
			xExe = xExe  & " " & agstrSessionID
			xExe = xExe  & " " & replace(agstrDateTime," ","-")
			xExe = xExe  & " " & agstrOutPutPath & agstrOutPutFile
			xExe = xExe  & " " & xBaseDate
			If Request("rdoJyoken") = "3" Then
				'レシピのみの場合、食材展開無し
				xExe = xExe  & " " & 0
			Else
				xExe = xExe  & " " & 1
			End If
			If Request("rdoHyojiKbn") = "1" Then
				xExe = xExe & " " & 1
			Else
				xExe = xExe & " " & 2
			End If
			'xExe = xExe  & " " & agstrOutPutPath & agstrOutPutFile & " " & xBaseDate & " " & Request("rdoJyoken")	
		Elseif Cstr(agPhase) = "2" then
			agstrOutPutPath = replace(RPT_OUTPUT_PATH,"\","\\") & "\\"              '出力ファイルパス
			agstrOutPutFile = "MenuShohinInfo"					                    '出力ファイル名
			agstrOutPutFile = agstrOutPutFile & replace(replace(replace(agstrDateTime," ",""),"/",""),":","") & ".csv"
			xBaseDate = Request("selDateY") & "/" & Right("00" & Request("selDateM"),2) & "/" & Right("00" & Request("selDateD"),2)
	
			xExe = replace(SERVER_EXEPATH_FDB,"\","\\") & "BatchFdb\\batchfdbmenucommodityCSV.bat" 
			xExe = xExe  & " " & agstrSessionID
			xExe = xExe  & " " & replace(agstrDateTime," ","-")
			xExe = xExe  & " " & agstrOutPutPath & agstrOutPutFile
			xExe = xExe  & " " & xBaseDate
			If Request("rdoJyoken") = "3" Then
				'レシピのみの場合、食材展開無し
				xExe = xExe  & " " & 0
			Else
				xExe = xExe  & " " & 1
			End If
			If Request("rdoHyojiKbn") = "1" Then
				xExe = xExe & " " & 1
			Else
				xExe = xExe & " " & 2
			End If
		End if
 
%>

<BODY onLoad="asShoriWindowOpen(<%=Request("hidTemplate")%>, <%=Session("wk_ComType")%>);" onunload="asWindowChk();">

	<%Else%>
<BODY onload="<%If CStr(agPhase) = "100" Then%>frmDownLoad.submit();<%End If%>" onunload="asWindowChk();">

	<%End If %>
	<FORM name="frmResult" action="crw.asp" method="post" target="fraResult">
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD NOWRAP align="center">
			<CENTER>
			<FONT color="red"><strong><%=apstrMsg%></strong></FONT></CENTER></td></tr>
	</TABLE>
	<INPUT type ="hidden" name="hidPhase" value=0>
	<INPUT type ="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<INPUT type ="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
	<INPUT type ="hidden" name="hidExe" value="<%=xExe%>">
	<INPUT type ="hidden" name="hidStyle" value="../../Safetyfood/common/ss_fm.css">
	<INPUT type ="hidden" name="hidOutPutPath" value="<%=agstrOutPutPath%>">
	<INPUT type ="hidden" name="hidOutPutFile" value="<%=agstrOutPutFile%>">
	<INPUT type ="hidden" name="hidTemplate" value="">
	</FORM>

	<FORM action="FileDL.asp" method="POST" name="frmDownLoad" target="fraMeisai">
		<INPUT type ="hidden" name="hidOutPutPath" value="<%=replace(agstrOutPutPath,"\\","\")%>">
		<INPUT type ="hidden" name="hidOutPutFile" value="<%=agstrOutPutFile%>">
	</FORM>

</BODY>
	
</HTML>
<% 
End sub
%>
