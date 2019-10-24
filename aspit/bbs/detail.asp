<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: detail.asp
'*  版数		: 001
'*  機能概要	: 詳細画面を表示する
'*  備考		:
'*  更新履歴	: 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴    : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴    : Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*  更新履歴　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*  更新履歴    : Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示  by ISP河野
'************************************************************************
%>
<%
	'■ 定数宣言
	'テーブル背景色
	Const P_CON_BGCOLOR_TITLE1 = "#FF6600"
	Const P_CON_BGCOLOR_TITLE2 = "#FFCC33"
	'掲示板データ配列
	Const P_CON_ROW_KJ_NAME           = 0	'投稿者名
	Const P_CON_ROW_KJ_MAIL           = 1	'ﾒｰﾙｱﾄﾞﾚｽ
	Const P_CON_ROW_KJ_POSTDATE       = 2	'投稿日時
	Const P_CON_ROW_KJ_TITLE          = 3	'ﾀｲﾄﾙ
	Const P_CON_ROW_KJ_FLG_MSTRES     = 4	'要回答ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_NAIYOU         = 5	'内容
	Const P_CON_ROW_KJ_KIKAN_FROM     = 6	'掲載期間From
	Const P_CON_ROW_KJ_KIKAN_TO       = 7	'掲載期間To
	Const P_CON_ROW_KJ_FLG_TEMP       = 8	'添付ﾌｧｲﾙ存在ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_SELFPOST   = 9	'自投稿ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_ANSWERABLE = 10	'回答可能ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_UPDATABLE  = 11	'修正可能ﾌﾗｸﾞ
	Const P_CON_ROW_KJ_FLG_ANSWERED   = 12	'被回答ﾌﾗｸﾞ
	'回答データ配列
	Const P_CON_ROW_KT_SEQNO          = 0	'連番
	Const P_CON_ROW_KT_RANK           = 1	'階層CD
	Const P_CON_ROW_KT_NAME           = 2	'回答者名
	Const P_CON_ROW_KT_UPDDATE        = 3	'最終更新日時
	Const P_CON_ROW_KT_FLG_UPDATED    = 4	'最終更新日時_赤字ﾌﾗｸﾞ
	Const P_CON_ROW_KT_TITLE          = 5	'回答ﾀｲﾄﾙ
	Const P_CON_ROW_KT_FLG_MSTRES     = 6	'要回答ﾌﾗｸﾞ
	Const P_CON_ROW_KT_NAIYOU         = 7	'内容
	Const P_CON_ROW_KT_FLG_TEMP       = 8	'添付ﾌｧｲﾙ存在ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_ANSWERABLE = 9	'回答可能ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_UPDATABLE  = 10	'修正可能ﾌﾗｸﾞ
	Const P_CON_ROW_KT_FLG_ANSWERED   = 11	'被回答ﾌﾗｸﾞ
	
	'■ 変数宣言
	Dim apintResultCd		'結果コード
	Dim apstrToukouCd		'投稿番号
	Dim apstrToukouCdCsv	'投稿番号CSV
	Dim apstrToukouCdPrev	'投稿番号(前)
	Dim apstrToukouCdNext	'投稿番号(次)
	Dim apintSeqNo			'連番
	Dim apblnFlgDel			'削除処理フラグ
	Dim apstrtProcid		'PGIDを設定
	
	'表示データ
	Dim apstrToukouName		'投稿者名
	Dim apstrToukouDate		'投稿日
	Dim apstrTitle			'タイトル
	Dim apblnMustRes		'要回答
	Dim apstrNaiyou			'内容
	Dim apstrKikanFrom		'掲載期間From
	Dim apstrKikanTo		'掲載期間To
	Dim apblnExistsFile		'ﾌｧｲﾙ存在ﾌﾗｸﾞ
	Dim apstrFileName		'ﾌｧｲﾙ名
	'掲示板データ
	Dim apintKjCnt			'掲示板データ件数(常に1)
	Dim aparrKjData()		'掲示板データ配列
	'回答データ
	Dim apintKtCnt			'回答件数
	Dim aparrKtData()		'回答データ配列
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
var subWin;
	
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();
	
// ｻﾌﾞｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin != null){
		if (subWin.closed == false){
			subWin.close();
		}
	}
}

// 『回答』ボタン押下処理
function afOnclickAns(vToukouCd, vSeqNo, vKaisou, vUpdFlg ,vProcid)
{
	// 既に開いているｻﾌﾞｳｨﾝﾄﾞｳを閉じる
	asWindowChk();
	
	var url
	var option
	url = 'kaitou.asp?hidToukouCd=' + vToukouCd + '&hidSeqNo=' + vSeqNo + '&hidKaisou=' + vKaisou + '&hidUpdFlg=' + vUpdFlg + '&hidProcid=' + vProcid;
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	//ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
	option = 'width=800,height=270,'
<%Else%>
	option = 'width=650,height=270,'
<%End If%>
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	subWin = window.open(url,'subWindow',option);
}

// 『投稿先一覧』ボタン押下処理
function afOnclickList(vToukouCd ,vProcid)
{
	// 既に開いているｻﾌﾞｳｨﾝﾄﾞｳを閉じる
	asWindowChk();
	
	var url
	var option
	url = 'sendList.asp?hidToukouCd=' + vToukouCd + '&hidMode=1' + '&hidProcid=' + vProcid;
	option = 'width=750,height=350,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	subWin = window.open(url,'subWindow',option);
}

-->
</SCRIPT>
<%
	'PGIDを取得
	apstrtProcid	 = Request("hidProcid")			

	'TOP画面から直接遷移してきた場合のため、セッションのPGIDを設定
	If CStr(Trim(Request("hidIntraFlg"))) = "0" Then
		apstrtProcid = "bbs"
	End If
	If CStr(Trim(Request("hidIntraFlg"))) = "1" Then
		apstrtProcid = "Intra"
	End If
%>
<%If (apstrtProcid = "bbs") Then%>
<TITLE>掲示板</TITLE>
<%Else%>
<TITLE>社内情報交換</TITLE>
<%End If%>
</HEAD>

<%	
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xarrToukouCd

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'◆ 引継値を取得
	apstrToukouCd    = Request("hidToukouCd")
	apstrToukouCdCsv = Request("hidToukouCdCsv")
	apblnFlgDel      = (Request("hidFlgDel") = 1)
	'連番
	apintSeqNo = 0
	If Request("hidSeqNo") <> "" Then
		apintSeqNo = CInt(Request("hidSeqNo"))
	End If
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("detail.asp", "asMain",apstrtProcid)
		Exit Sub
	End If

'Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示 Del ++
'	'◆ 削除フラグが立っている場合、削除処理実行
'	If apblnFlgDel Then
'		'トランザクションを開始
'		objConn.BeginTrans
'		
'		'削除処理を実行
'		If Not afDeleteData() Then
'			'ロールバック
'			objConn.RollbackTrans
'			'DB接続解除
'			Call cfCloseDatabase
'			'結果表示
'			Call asResultHTML()
'			Exit Sub
'		End If
'		
'		'コミット
'		objConn.CommitTrans
'		
'		'投稿を削除した場合、処理確認メッセージを表示して処理終了
'		If apintSeqNo = 0 Then
'			'DB接続解除
'			Call cfCloseDatabase
'			apintResultCd = 3
'			Call asResultHTML()
'			Exit Sub
'		End If
'	End If
'Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示 Del --
	
	'◆ 画面表示処理
	'前へ・次へボタンの表示設定
	apstrToukouCdPrev = ""
	apstrToukouCdNext = ""
	xarrToukouCd = Split(apstrToukouCdCsv, ",")
	For xIdx = 0 To Ubound(xarrToukouCd)
		If apstrToukouCd = Trim(xarrToukouCd(xIdx)) Then
			If xIdx <> 0 Then
				apstrToukouCdNext = Trim(xarrToukouCd(xIdx - 1))
			End If
			If xIdx < Ubound(xarrToukouCd) Then
				apstrToukouCdPrev = Trim(xarrToukouCd(xIdx + 1))
			End If	
			Exit For
		End If
	Next
		
	'表示データを取得
	If Not afGetDispData() Then
		'DB接続解除
		Call cfCloseDatabase
		'結果表示
		Call asResultHTML()
		Exit Sub
	End If
		
	'DB接続解除
	Call cfCloseDatabase
		
	'データ表示HTML作成
	Call asMakeHTML
	
End Sub
%>


<%
Function afDeleteData
'************************************************************************
'*  関数名　　: Function afDeleteData() 
'*  版数　　　: 001
'*  機能概要　: 掲示板削除処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xSql
	Dim xarrTemp()
	Dim xlngTemp
	
	afDeleteData = False
	
	'削除対象別処理
	If apintSeqNo = 0 Then
		'☆ 新規投稿削除の場合 ☆
		
		'%%%%%%%%%%% ① 既に回答されていないかチェック %%%%%%%%%%%
		xSql = ""
		xSql = xSql & "SELECT 回答ﾌﾗｸﾞ"
		xSql = xSql & "  FROM MP_掲示板回答"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xlngTemp, xarrTemp, False)
			Case SQL_NG
				'エラー
				apintResultCd = 99
				Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
				Exit Function
			Case SQL_DATA_NONE
				'回答無し
			Case Else
				'既に回答あり
				apintResultCd = 30
				Exit Function
		End Select
		
		'%%%%%%%%%%% ② MP_掲示板新規の削除 %%%%%%%%%%%
		xSql = ""
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM MP_掲示板新規"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
			Exit Function
		End If
	
		'%%%%%%%%%%% ③ M_掲示板投稿先の削除 %%%%%%%%%%%
		xSql = ""
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM M_掲示板投稿先"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
			Exit Function
		End If
	
		'%%%%%%%%%%% ④ M_掲示板ｽﾃｰﾀｽの削除 %%%%%%%%%%%
		xSql = ""
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
			Exit Function
		End If
		
	Else
		'☆ 回答削除の場合 ☆
		
		'%%%%%%%%%%% ① 既に回答されていないかチェック %%%%%%%%%%%
		xSql = ""
		xSql = xSql & "SELECT 回答ﾌﾗｸﾞ"
		xSql = xSql & "  FROM MP_掲示板回答"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		xSql = xSql & "   AND 連番 = " & apintSeqNo
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xlngTemp, xarrTemp, False)
			Case SQL_NG
				'エラー
				apintResultCd = 99
				Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				apintResultCd = 98
				Exit Function
			Case Else
				If Trim(CStr(xarrTemp(0, 0))) = "1" Then
					'既に回答されている場合
					apintResultCd = 30
					Exit Function
				End If
		End Select
		
		'%%%%%%%%%%% ② 削除対象回答ﾃﾞｰﾀの回答対象の回答ﾌﾗｸﾞを0にセット %%%%%%%%%%%
		'MP_掲示板回答
		xSql = ""
		xSql = xSql & "UPDATE MP_掲示板回答"
		xSql = xSql & "   SET 回答ﾌﾗｸﾞ = 0"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		xSql = xSql & "   AND 連番 = (SELECT 回答対象連番"
		xSql = xSql & "                 FROM MP_掲示板回答"
		xSql = xSql & "                WHERE 投稿番号 = '" & apstrToukouCd & "'"
		xSql = xSql & "                  AND 連番 = " & apintSeqNo
		xSql = xSql & "              )"
		'SQL実行
		If Not cfExecSql(xSql) Then
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
			Exit Function
		End If
		
		'M_掲示板ｽﾃｰﾀｽ
		xSql = ""
		xSql = xSql & "UPDATE M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & "   SET M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0"
		xSql = xSql & "  FROM M_掲示板ｽﾃｰﾀｽ"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       MP_掲示板回答"
		xSql = xSql & "    ON M_掲示板ｽﾃｰﾀｽ.投稿番号       = MP_掲示板回答.投稿番号"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.連番           = MP_掲示板回答.回答対象連番"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿元企業区分 = MP_掲示板回答.回答先企業区分"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿元企業CD   = MP_掲示板回答.回答先企業CD"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD   = MP_掲示板回答.回答先店舗CD"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = MP_掲示板回答.回答元企業区分"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = MP_掲示板回答.回答元企業CD"
		xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = MP_掲示板回答.回答元店舗CD"
		xSql = xSql & " WHERE M_掲示板ｽﾃｰﾀｽ.投稿番号 = '" & apstrToukouCd & "'"
		xSql = xSql & "   AND MP_掲示板回答.連番 = " & apintSeqNo
		'SQL実行
		If Not cfExecSql(xSql) Then
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
			Exit Function
		End If
		
		'%%%%%%%%%%% ③ MP_掲示板回答からデータを削除 %%%%%%%%%%%
		xSql = ""
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM MP_掲示板回答"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		xSql = xSql & "   AND 連番 = " & apintSeqNo
		'SQL実行
		If Not cfExecSql(xSql) Then
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afDeleteData", xSql, apstrtProcid)
			Exit Function
		End If
		
	End If
	
	'正常終了
	afDeleteData = True
End Function
%>

<%
Function afGetDispData
'************************************************************************
'*  関数名　　: Function afGetDispData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintComType
	
	afGetDispData = False
	
	'ログイン種別の設定
	Select Case CInt(Session("ComType"))
		Case 4
			xintComType = 3
		Case Else
			xintComType = CInt(Session("ComType"))
	End Select
	
	'%%%%%%%%%%% ① MP_掲示板新規のデータを取得 %%%%%%%%%%%
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT TBL_投稿者名称.名称"
	xSql = xSql & "     , IsNull(MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ, '')"
	xSql = xSql & "     , Convert(Varchar, MP_掲示板新規.投稿日,120)"
	xSql = xSql & "     , MP_掲示板新規.ﾀｲﾄﾙ"
	xSql = xSql & "     , MP_掲示板新規.要回答ﾌﾗｸﾞ"
	xSql = xSql & "     , MP_掲示板新規.内容"
	xSql = xSql & "     , MP_掲示板新規.掲載期間開始日"
	xSql = xSql & "     , MP_掲示板新規.掲載期間終了日"
	xSql = xSql & "     , CASE WHEN MP_掲示板新規.添付ﾌﾗｸﾞ <> 0"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 添付ﾌｧｲﾙ存在ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    MP_掲示板新規.企業区分 = " & xintComType
	xSql = xSql & "                  AND MP_掲示板新規.企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板新規.店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 自投稿ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    (   MP_掲示板新規.企業区分 <> " & xintComType
	xSql = xSql & "                       OR MP_掲示板新規.企業CD   <> " & Session("ComCd")
	xSql = xSql & "                       OR MP_掲示板新規.店舗CD   <> " & Session("BrcCd")
	xSql = xSql & "                      )"
	xSql = xSql & "                  AND TBL_自回答.投稿番号 Is Null"
	xSql = xSql & "                  AND Convert(Varchar,ISNULL(MP_掲示板新規.回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "                  AND " & Session("ComType") & " <> 1"
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 回答可能ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    MP_掲示板新規.企業区分 = " & xintComType
	xSql = xSql & "                  AND MP_掲示板新規.企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板新規.店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                  AND " & Session("ComType") & " <> 1"
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 修正可能ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN TBL_被回答.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 被回答ﾌﾗｸﾞ"
	xSql = xSql & "  FROM MP_掲示板新規"
	xSql = xSql & "  LEFT JOIN"	
	xSql = xSql & "       (" & afGetSqlToukousyaName(0)
	xSql = xSql & "       ) AS TBL_投稿者名称"
	xSql = xSql & "    ON MP_掲示板新規.企業区分 = TBL_投稿者名称.企業区分"
	xSql = xSql & "   AND MP_掲示板新規.企業CD   = TBL_投稿者名称.企業CD"
	xSql = xSql & "   AND MP_掲示板新規.店舗CD   = TBL_投稿者名称.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT DISTINCT 投稿番号"
	xSql = xSql & "          FROM MP_掲示板回答"
	xSql = xSql & "         WHERE MP_掲示板回答.階層CD = 1"
	xSql = xSql & "           AND MP_掲示板回答.回答元企業区分 = " & xintComType
	xSql = xSql & "           AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
	xSql = xSql & "           AND MP_掲示板回答.投稿番号 = '" & apstrToukouCd & "'"
	xSql = xSql & "       ) TBL_自回答"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_自回答.投稿番号"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT DISTINCT 投稿番号"
	xSql = xSql & "          FROM MP_掲示板回答"
	xSql = xSql & "         WHERE MP_掲示板回答.階層CD = 1"
	xSql = xSql & "           AND MP_掲示板回答.回答先企業区分 = " & xintComType
	xSql = xSql & "           AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "           AND MP_掲示板回答.投稿番号 = '" & apstrToukouCd & "'"
	xSql = xSql & "       ) TBL_被回答"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = TBL_被回答.投稿番号"
	xSql = xSql & " WHERE MP_掲示板新規.投稿番号 = '" & apstrToukouCd & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKjCnt, aparrKjData, False)
		Case SQL_NG
			'エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afGetDispData", xSql, apstrtProcid)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintResultCd = 98
			Exit Function
	End Select
	
	'%%%%%%%%%%% ② MP_掲示板回答のデータを取得 %%%%%%%%%%%
	xSql = ""
	xSql = xSql & "SELECT MP_掲示板回答.連番"
	xSql = xSql & "     , MP_掲示板回答.階層CD"
	xSql = xSql & "     , TBL_投稿者名称.名称"
	xSql = xSql & "     , MP_掲示板回答.更新日付"
	xSql = xSql & "     , CASE WHEN MP_掲示板回答.更新日付 > TBL_下位回答.最古更新日時"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 日付赤字ﾌﾗｸﾞ"
	xSql = xSql & "     , MP_掲示板回答.ﾀｲﾄﾙ"
	xSql = xSql & "     , MP_掲示板回答.要回答ﾌﾗｸﾞ"
	xSql = xSql & "     , MP_掲示板回答.内容"
	xSql = xSql & "     , MP_掲示板回答.添付ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    TBL_回答済み.投稿番号 Is Null"
	xSql = xSql & "                  AND MP_掲示板回答.回答先企業区分 = " & xintComType
	xSql = xSql & "                  AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                  AND Convert(Varchar,ISNULL(MP_掲示板新規.回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "                  AND " & Session("ComType") & " <> 1"
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 回答可能ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN (    MP_掲示板回答.回答元企業区分 = " & xintComType
	xSql = xSql & "                  AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
	xSql = xSql & "                  AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
	xSql = xSql & "                  AND Convert(Varchar,ISNULL(MP_掲示板新規.回答期限日,GetDate()),111) >= Convert(Varchar,Getdate(),111)"
	xSql = xSql & "                  AND " & Session("ComType") & " <> 1"
	xSql = xSql & "                 )"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 修正可能ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN TBL_回答済み.投稿番号 Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0"
	xSql = xSql & "        END AS 被回答ﾌﾗｸﾞ"
	xSql = xSql & "  FROM MP_掲示板新規"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MP_掲示板回答"
	xSql = xSql & "    ON MP_掲示板新規.投稿番号 = MP_掲示板回答.投稿番号"
	xSql = xSql & "  LEFT JOIN"	
	xSql = xSql & "       (" & afGetSqlToukousyaName(0)
	xSql = xSql & "       ) AS TBL_投稿者名称"
	xSql = xSql & "    ON MP_掲示板回答.回答元企業区分 = TBL_投稿者名称.企業区分"
	xSql = xSql & "   AND MP_掲示板回答.回答元企業CD   = TBL_投稿者名称.企業CD"
	xSql = xSql & "   AND MP_掲示板回答.回答元店舗CD   = TBL_投稿者名称.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT MP_掲示板回答.投稿番号"
	xSql = xSql & "             , MP_掲示板回答.連番"
	xSql = xSql & "             , CASE WHEN TBL_下位回答.投稿番号 Is Null"
	xSql = xSql & "                    THEN '9999/99/99'"
	xSql = xSql & "                    ELSE MIN(TBL_下位回答.更新日付)"
	xSql = xSql & "                END AS 最古更新日時"
	xSql = xSql & "          FROM MP_掲示板回答"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               MP_掲示板回答 AS TBL_下位回答"
	xSql = xSql & "            ON MP_掲示板回答.投稿番号   = TBL_下位回答.投稿番号"
	xSql = xSql & "           AND MP_掲示板回答.回答親連番 = TBL_下位回答.回答親連番"
	xSql = xSql & "           AND MP_掲示板回答.階層CD     < TBL_下位回答.階層CD"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               MP_掲示板回答.投稿番号"
	xSql = xSql & "             , MP_掲示板回答.連番"
	xSql = xSql & "             , TBL_下位回答.投稿番号"
	xSql = xSql & "       ) AS TBL_下位回答"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号 = TBL_下位回答.投稿番号"
	xSql = xSql & "   AND MP_掲示板回答.連番 = TBL_下位回答.連番"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MP_掲示板回答 AS TBL_回答済み"
	xSql = xSql & "    ON MP_掲示板回答.投稿番号 = TBL_回答済み.投稿番号"
	xSql = xSql & "   AND MP_掲示板回答.連番 = TBL_回答済み.回答対象連番"
	xSql = xSql & " WHERE MP_掲示板新規.投稿番号 = '" & apstrToukouCd & "'"
	xSql = xSql & "   AND MP_掲示板回答.投稿番号 Is Not Null"
	If xintComType <> 1 Then
		'Aspit管理者以外の場合、閲覧可能な回答のみ抽出
		xSql = xSql & "   AND (   MP_掲示板新規.閲覧ﾌﾗｸﾞ = 1"
		xSql = xSql & "        OR (    MP_掲示板回答.回答元企業区分 = " & xintComType
		xSql = xSql & "            AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
		xSql = xSql & "            AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd")
		xSql = xSql & "           )"
		xSql = xSql & "        OR (    MP_掲示板回答.回答先企業区分 = " & xintComType
		xSql = xSql & "            AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
		xSql = xSql & "            AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
		xSql = xSql & "           )"
		xSql = xSql & "       )"
	End If
	xSql = xSql & " ORDER BY "
	xSql = xSql & "       MP_掲示板新規.投稿番号 desc"
	xSql = xSql & "     , MP_掲示板回答.回答親連番"
	xSql = xSql & "     , MP_掲示板回答.階層CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKtCnt, aparrKtData, False)
		Case SQL_NG	'☆エラー
			apintResultCd = 99
			Call asOutputDBErrLogBBS(Err, "detail.asp", "afGetDispData", xSql, apstrtProcid)
			Exit Function
	End Select
	
	'以降のデータ更新処理はASPIT管理者ログイン以外の場合のみ実行する
	If CStr(Session("ComType")) = "1" Then
		afGetDispData = True
		Exit Function
	End If
	
	'%%%%%%%%%%% ③ 表示対象データ全ての既読ﾌﾗｸﾞを立てる %%%%%%%%%%%
	'自分あての投稿・回答でM_掲示板ｽﾃｰﾀｽが存在しない場合データを作成
	xSql = ""
	xSql = xSql & "INSERT INTO M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "     ( 投稿番号"
	xSql = xSql & "     , 連番"
	xSql = xSql & "     , 投稿元企業区分"
	xSql = xSql & "     , 投稿元企業CD"
	xSql = xSql & "     , 投稿元店舗CD"
	xSql = xSql & "     , 投稿先企業区分"
	xSql = xSql & "     , 投稿先企業CD"
	xSql = xSql & "     , 投稿先店舗CD"
	xSql = xSql & "     , 回答ﾌﾗｸﾞ"
	xSql = xSql & "     , 既読ﾌﾗｸﾞ"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付)"
	xSql = xSql & "SELECT TBL_被投稿データ.投稿番号"
	xSql = xSql & "     , TBL_被投稿データ.連番"
	xSql = xSql & "     , TBL_被投稿データ.元企業区分"
	xSql = xSql & "     , TBL_被投稿データ.元企業CD"
	xSql = xSql & "     , TBL_被投稿データ.元店舗CD"
	xSql = xSql & "     , " & xintComType
	xSql = xSql & "     , " & Session("ComCd")
	xSql = xSql & "     , " & Session("BrcCd")
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , '" & Session("LogonID") & "'"
	xSql = xSql & "     , '" & cfSetDatetime() & "'"
	xSql = xSql & "  FROM (SELECT MP_掲示板新規.投稿番号 AS 投稿番号"
	xSql = xSql & "             , 0                     AS 連番"
	xSql = xSql & "             , MP_掲示板新規.企業区分 AS 元企業区分"
	xSql = xSql & "             , MP_掲示板新規.企業CD   AS 元企業CD"
	xSql = xSql & "             , MP_掲示板新規.店舗CD   AS 元店舗CD"
	xSql = xSql & "          FROM MP_掲示板新規"
	xSql = xSql & "         WHERE MP_掲示板新規.投稿番号 = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND (   MP_掲示板新規.企業区分 <> " & xintComType
	xSql = xSql & "                OR MP_掲示板新規.企業CD   <> " & Session("ComCd")
	xSql = xSql & "                OR MP_掲示板新規.店舗CD   <> " & Session("BrcCd")
	xSql = xSql & "               )"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT MP_掲示板回答.投稿番号       AS 投稿番号"
	xSql = xSql & "             , MP_掲示板回答.連番           AS 連番"
	xSql = xSql & "             , MP_掲示板回答.回答元企業区分 AS 元企業区分"
	xSql = xSql & "             , MP_掲示板回答.回答元企業CD   AS 元企業CD"
	xSql = xSql & "             , MP_掲示板回答.回答元店舗CD   AS 元店舗CD"
	xSql = xSql & "          FROM MP_掲示板回答"
	xSql = xSql & "         WHERE MP_掲示板回答.投稿番号 = '" & apstrToukouCd & "'"
	xSql = xSql & "           AND MP_掲示板回答.回答先企業区分 = " & xintComType
	xSql = xSql & "           AND MP_掲示板回答.回答先企業CD   = " & Session("ComCd")
	xSql = xSql & "           AND MP_掲示板回答.回答先店舗CD   = " & Session("BrcCd")
	xSql = xSql & "       ) AS TBL_被投稿データ"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "    ON TBL_被投稿データ.投稿番号    = M_掲示板ｽﾃｰﾀｽ.投稿番号"
	xSql = xSql & "   AND TBL_被投稿データ.連番        = M_掲示板ｽﾃｰﾀｽ.連番"
	xSql = xSql & "   AND TBL_被投稿データ.元企業区分  = M_掲示板ｽﾃｰﾀｽ.投稿元企業区分"
	xSql = xSql & "   AND TBL_被投稿データ.元企業CD    = M_掲示板ｽﾃｰﾀｽ.投稿元企業CD"
	xSql = xSql & "   AND TBL_被投稿データ.元店舗CD    = M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD"
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintComType
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
	xSql = xSql & " WHERE M_掲示板ｽﾃｰﾀｽ.投稿番号 Is Null"
	'SQL実行
	If Not cfExecSql(xSql) Then
		'エラー
		apintResultCd = 99
		Call asOutputDBErrLogBBS(Err, "detail.asp", "afGetDispData", xSql, apstrtProcid)
		Exit Function
	End If
	
	'自分あての投稿・回答のM_掲示板ｽﾃｰﾀｽの既読ﾌﾗｸﾞを立てる
	xSql = ""
	xSql = xSql & "UPDATE M_掲示板ｽﾃｰﾀｽ"
	xSql = xSql & "   SET 既読ﾌﾗｸﾞ = 1"
	xSql = xSql & "     , ﾕｰｻﾞID   = '" & Session("LogonID") & "'"
	xSql = xSql & "     , 更新日付 = '" & cfSetDatetime() & "'"
	xSql = xSql & " WHERE M_掲示板ｽﾃｰﾀｽ.投稿番号 = '" & apstrToukouCd & "'"
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xintComType
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD   = " & Session("ComCd")
	xSql = xSql & "   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD   = " & Session("BrcCd")
	'SQL実行
	If Not cfExecSql(xSql) Then
		'エラー
		apintResultCd = 99
		Call asOutputDBErrLogBBS(Err, "detail.asp", "afGetDispData", xSql, apstrtProcid)
		Exit Function
	End If
	
	'正常終了
	afGetDispData = True
End Function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  版数　　　: 001
'*  機能概要　: 詳細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xIdx	'ループカウンタ

'Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示 Mod ++
    Dim onLoadAlert
	onLoadAlert = ""
	
	'◆ 削除フラグが立っている場合、削除処理キャンセルされたため、削除押下時と同じメッセージ表示
	If apblnFlgDel Then
	    onLoadAlert = "alert('現在メンテナンス中のため、更新処理できません。\n時間を置いてから再度お試しください。');"
	End If
%>
<BODY style="margin:0px;" onload="location.href='#aSeqNo<%= apintSeqNo%>';<%= onLoadAlert%>" onunload="asWindowChk();">
<%'Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示 Mod -- %>
<TABLE cellspacing="0" cellpadding="0" border="0">
<%'******** ヘッダ画像 ********%>
<TR>
	<%'掲示板と社内情報交換でヘッダ画像を変更%>
	<%If (apstrtProcid = "bbs") Then%>
	<TD><IMG src="../Image/header/bbs_detail.gif" width="776" height="55"></TD>
	<%Else%>
	<TD><IMG src="../Image/header/intra_detail.gif" width="776" height="55"></TD>
	<%End If%>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** 『TOP』ボタン ********%>
<TR>
	<TD style="text-align:left">
		<TABLE width="750" border="0" cellspacing="0" cellpadding="0"> 
		<TR>
			<TD width="4%">
			</TD>
			<TD width="*"  style="text-align:left"> 
				<FORM name="frmTop" action="../portal/default.asp" method="post">
					<INPUT type="image" name=btnTop" src="../Image/button/top-go.gif" width="85" height="27">
				</FORM>
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%'******** その他ボタン ********%>
<TR>
	<TD style="text-align:left;margin-top:-30px">
		<TABLE width="750" border="0" cellspacing="0" cellpadding="0">
		<TR>
			<TD width="4%">
			</TD>
			<%'-------- 『一覧へ』『回答』 --------%>
			<TD nowrap width="32%" style="text-align:left">
				<INPUT type="image" width="85" height="27" name="btnBack" src="../Image/button/back.gif"    onclick="asWindowChk();document.frmBack.submit();">
				<%If aparrKjData(P_CON_ROW_KJ_FLG_ANSWERABLE, 0) = "1" Then%>
				<INPUT type="image" width="85" height="27" name="btnAns"  src="../Image/button/kaitou.gif"  onclick="afOnclickAns('<%= apstrToukouCd%>','0','0','0','<%= apstrtProcid%>');">
				<%End If%>
			</TD>
			<%'-------- 『前へ』『次へ』 --------%>
			<TD nowrap width="32%" style="text-align:center">
				<INPUT type="image" width="85" height="27" name="btnPrev" src="../Image/button/front.gif"   onclick="asWindowChk();document.frmReload.hidToukouCd.value='<%= apstrToukouCdPrev%>'; document.frmReload.submit();" <%If apstrToukouCdPrev = "" Then Response.Write("style=""visibility:hidden;""") End If%>>
				<INPUT type="image" width="85" height="27" name="btnNext" src="../Image/button/next.gif"    onclick="asWindowChk();document.frmReload.hidToukouCd.value='<%= apstrToukouCdNext%>'; document.frmReload.submit();" <%If apstrToukouCdNext = "" Then Response.Write("style=""visibility:hidden;""") End If%>>
			</TD>
			<%'-------- 『修正』『削除』 --------%>
			<TD nowrap width="32%" style="text-align:right">
				<%If aparrKjData(P_CON_ROW_KJ_FLG_UPDATABLE, 0) = "1" Then%>
				<INPUT type="image" width="85" height="27" name="btnUpd"  src="../Image/button/shuusei.gif" onclick="afOnclickUpd('<%= aparrKjData(P_CON_ROW_KJ_FLG_ANSWERED, 0)%>');">
				<INPUT type="image" width="85" height="27" name="btnDel"  src="../Image/button/delete.gif"  onclick="afOnclickDel('0','<%= aparrKjData(P_CON_ROW_KJ_FLG_ANSWERED, 0)%>');">
				<%End If%>
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** 投稿者情報 ********%>
<TR>
	<TD align="center">
		<TABLE width="100%" border="0" cellspacing="0" cellpadding="0">
		<TR>
			<TD width="500px" align="center" style="color:purple;">
				投稿者：<%= aparrKjData(P_CON_ROW_KJ_NAME, 0)%>
				<%If aparrKjData(P_CON_ROW_KJ_MAIL, 0) <> "" Then%>
				＜<A href="mailto:<%= aparrKjData(P_CON_ROW_KJ_MAIL, 0)%>"><FONT color="purple"><%= aparrKjData(P_CON_ROW_KJ_MAIL, 0)%></FONT></A>＞
				<%End If%>
			</TD>
			<TD width="*" align="center" style="color:purple;">
				投稿日：<%= Format(aparrKjData(P_CON_ROW_KJ_POSTDATE, 0), "yyyy年mm月dd日 hh時nn分")%>
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** 投稿詳細情報表示 ********%>
<TR>
	<TD style="text-align:center">
		<TABLE width="630" border="0" cellspacing="0" cellpadding="0" align="center">
		<%'-------- タイトル --------%>
		<TR>
			<TD nowrap width="15%" align="left" valign="top">
				<IMG width="73px" height="17px" src="../Image/midashi/title.gif">
			</TD>
			<TD nowrap width="*" align="left">
				<%= cfGetHtmlDisplayStr(aparrKjData(P_CON_ROW_KJ_TITLE, 0))%>
			</TD>
		</TR>
		<TR>
			<TD style="height:10px;"></TD>
		</TR>
		<%'-------- 回答要求 --------%>
		<TR>
			<TD nowrap align="left" valign="top">
				<IMG width="73px" height="17px" src="../Image/midashi/kaitou-youkyu.gif">
			</TD>
			<TD nowrap align="left">
				<%If aparrKjData(P_CON_ROW_KJ_FLG_MSTRES, 0) = "1" Then%>
				有り
				<%Else%>
				無し
				<%End If%>
			</TD>
		</TR>
		<TR>
			<TD style="height:10px;"></TD>
		</TR>
		<%'-------- 内容 --------%>
		<TR>
			<TD nowrap align="left" valign="top">
				<IMG width="73px" height="17px" src="../Image/midashi/naiyou.gif">
			</TD>
			<TD align="left" style="word-break:break-all;">
				<%= cfGetHtmlDisplayStr(aparrKjData(P_CON_ROW_KJ_NAIYOU, 0))%>
			</TD>
		</TR>
		<TR>
			<TD style="height:10px;"></TD>
		</TR>
		<%'-------- 掲載期間 --------%>
		<TR>
			<TD nowrap align="left" valign="top">
				<IMG width="73px" height="17px" src="../Image/midashi/keisai_kikan.gif">
			</TD>
			<TD nowrap align="left">
				<%= Format(aparrKjData(P_CON_ROW_KJ_KIKAN_FROM, 0), "yyyy年mm月dd日")%>&nbsp;～&nbsp;<%= Format(aparrKjData(P_CON_ROW_KJ_KIKAN_TO, 0), "yyyy年mm月dd日")%>
			</TD>
		</TR>
		<TR>
			<TD style="height:10px;"></TD>
		</TR>
		<%'-------- 添付ファイル(存在する場合のみ表示) --------%>
		<%If aparrKjData(P_CON_ROW_KJ_FLG_TEMP, 0) Then%>
		<TR>
			<TD nowrap align="left" valign="top">
				<IMG width="73px" height="17px" src="../Image/midashi/file.gif">
			</TD>
			<TD nowrap align="left">
				<IFRAME name="ifraFile" height="15" width="100%" src="filedownload.asp?hidToukouCd=<%= apstrToukouCd%>&hidSeqNo=0&hidProcid=<%= apstrtProcid%>" scrolling="no" frameborder="0" marginheight=0 marginwidth=0 framespacing=0>
				</IFRAME>
			</TD>
		</TR>
		<TR>
			<TD style="height:10px;"></TD>
		</TR>
		<%End If%>
		<%'-------- 投稿先一覧(自投稿の場合のみ表示) --------%>
		<%If aparrKjData(P_CON_ROW_KJ_FLG_SELFPOST, xIdx) = "1" Then%>
		<TR>
			<TD nowrap width="15%" align="left" valign="top">
				&nbsp;
			</TD>
			<TD nowrap width="80%" align="left">
				<INPUT type="button" Name="btnToukousaki" value="投稿先一覧" width="30" height="30" onclick="afOnclickList('<%= apstrToukouCd%>','<%= apstrtProcid%>');">
			</TD>
		</TR>
		<TR>
			<TD style="height:10px;"></TD>
		</TR>
		<%End If%>
		</TABLE>
	</TD>
</TR>
<%'******** 回答詳細情報表示(閲覧可能な回答が存在する場合のみ表示) ********%>
<%If apintKtCnt > 0 Then%>
<!--chg sta Rev 11.1.26-->
<tr height="10px"><td></td></tr>
<TR>
	<TD align="center">
		<%'-------- ライン --------%>
		<HR size="3px" width="630" color="gray" style="padding:0px 0px 0px 0px;margin:0px 0px 0px 0px;" align="center">
		<HR size="1px" width="630" color="gray" style="padding:0px 0px 0px 0px;margin:-12px 0px 0px 0px;" align="center">
	</td>
</tr>
<tr height="10px"><td></td></tr>
<tr>
	<td>
		<%'-------- 回答一覧 --------%>
		<TABLE width="630" border="0" cellspacing="0" cellpadding="0" align="center">
		<TR>
			<TD style="vertical-align:middle; width:20px;">
				<IMG src="../image/mark/indexred.gif" width="13px" height="25px">
			</TD>
			<TD style="vertical-align:middle;">
				<FONT size="5" style="margin-bottom:10px; font-size:210%;">回答一覧</FONT>
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<!--chg end Rev 11.1.26-->
<%'▼▼▼ 回答ループ開始 ▼▼▼%>
<%For xIdx = 0 To (apintKtCnt - 1)%>
<TR>
	<TD style="text-align:center">
		<A name="aSeqNo<%= Trim(aparrKtData(P_CON_ROW_KT_SEQNO, xIdx))%>"><BR></A>
		<TABLE width="630" border="0" cellspacing="0" cellpadding="0" style="margin-top:10px;" align="center">
		<%'-------- 処理ボタン(回答可または修正可の場合のみ表示) --------%>
		<%If (aparrKtData(P_CON_ROW_KT_FLG_ANSWERABLE, xIdx) = "1") Or (aparrKtData(P_CON_ROW_KT_FLG_UPDATABLE, xIdx) = "1") Then%>
		<TR>
			<TD style="text-align:right">
				<%'『回答』%>
				<%If aparrKtData(P_CON_ROW_KT_FLG_ANSWERABLE, xIdx) = "1" Then%>
				<INPUT type="image" width="85" height="27" name="btnAns<%= xIdx%>" src="../Image/button/kaitou.gif"  onclick="afOnclickAns('<%= apstrToukouCd%>','<%= aparrKtData(P_CON_ROW_KT_SEQNO, xIdx)%>','<%= aparrKtData(P_CON_ROW_KT_RANK, xIdx)%>','0','<%= apstrtProcid%>');">
				<%End If%>
				<%'『修正』、『削除』%>
				<%If aparrKtData(P_CON_ROW_KT_FLG_UPDATABLE, xIdx) = "1" Then%>
				<INPUT type="image" width="85" height="27" name="btnUpd<%= xIdx%>" src="../Image/button/shuusei.gif" onclick="afOnclickUpd2('<%= apstrToukouCd%>','<%= aparrKtData(P_CON_ROW_KT_SEQNO, xIdx)%>','<%= aparrKtData(P_CON_ROW_KT_RANK, xIdx)%>','<%= aparrKtData(P_CON_ROW_KT_FLG_ANSWERED, xIdx)%>','<%= apstrtProcid%>');">
				<INPUT type="image" width="85" height="27" name="btnDel<%= xIdx%>" src="../Image/button/delete.gif"  onclick="afOnclickDel('<%= aparrKtData(P_CON_ROW_KT_SEQNO, xIdx)%>','<%= aparrKtData(P_CON_ROW_KT_FLG_ANSWERED, xIdx)%>');">
				<%End If%>
			</TD>
		</TR>
		<%End If%>
		<%'-------- 回答内容 --------%>
		<TR>
			<TD style="text-align:center">
				<TABLE width="100%" border="1" cellspacing="0" cellpadding="2">
				<TR>
					<TD width="13%" style="text-align:center;" bgcolor="<%= P_CON_BGCOLOR_TITLE1%>">
						<FONT color="white">回答者</FONT>
					</TD>
					<TD width="44%" style="text-align:left">
						<%= aparrKtData(P_CON_ROW_KT_NAME, xIdx)%>
					</TD>
					<TD width="13%" style="text-align:center;" bgcolor="<%= P_CON_BGCOLOR_TITLE2%>">
						最終更新日時
					</TD>
					<TD width="20%" style="text-align:left">
						<%If aparrKtData(P_CON_ROW_KT_FLG_UPDATED, xIdx) = "1" Then%>
						<FONT color="red">
						<%Else%>
						<FONT color="black">
						<%End If%>
						<%= aparrKtData(P_CON_ROW_KT_UPDDATE, xIdx)%>
						</FONT>
					</TD>
				</TR>
				<TR>
					<TD style="text-align:center" bgcolor="<%= P_CON_BGCOLOR_TITLE2%>">
						回答ﾀｲﾄﾙ
					</TD>
					<TD style="text-align:left; word-break:break-all;">
						<%= aparrKtData(P_CON_ROW_KT_TITLE, xIdx)%>
					</TD>
					<TD style="text-align:center" bgcolor="<%= P_CON_BGCOLOR_TITLE2%>">
						回答要求
					</TD>
					<TD style="text-align:left">
						<%If aparrKtData(P_CON_ROW_KT_FLG_MSTRES, xIdx) = "1" Then%>
						有り
						<%Else%>
						無し
						<%End If%>
					</TD>
				</TR>
				<TR>
					<TD style="text-align:center" bgcolor="<%= P_CON_BGCOLOR_TITLE2%>">
						回答内容
					</TD>
					<TD style="text-align:left" colspan="3" style="word-break:break-all;">
						<%= Replace(aparrKtData(P_CON_ROW_KT_NAIYOU, xIdx),vbCrLf,"<BR>")%>
					</TD>
				</TR>
				<%If aparrKtData(P_CON_ROW_KT_FLG_TEMP, xIdx) = "1" Then%>
				<TR>
					<TD width="10%" style="text-align:center" bgcolor="<%= P_CON_BGCOLOR_TITLE2%>">
						添付ファイル
					</TD>
					<TD style="text-align:left" colspan="3">
						<IFRAME name="ifraFile" height="14" src="filedownload.asp?hidToukouCd=<%= apstrToukouCd%>&hidSeqNo=<%= aparrKtData(P_CON_ROW_KT_SEQNO, xIdx)%>" height="30px" scrolling="no" frameborder="0" marginheight=0 marginwidth=0 framespacing=0>
						</IFRAME>
					</TD>
				</TR>
				<%End If%>
				</TABLE>
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<TR>
	<TD style="height:20px;"></TD>
</TR>
<%Next%>
<%'▲▲▲ 回答ループ終了 ▲▲▲%>
<TR>
	<TD style="height:20px;"></TD>
</TR>
<%End If%>
</TABLE>


<%'******** 『一覧へ』フォーム ********%>
<%If (apstrtProcid = "bbs") Then%>
<FORM name="frmBack" action="default.asp" method="post" target="_self">
<%Else%>
<FORM name="frmBack" action="default_intra.asp" method="post" target="_self">
<%End If%>
	<INPUT type="hidden" name="hidDispMode"    value="2">
	<%'前画面の検索条件%>
	<%Call asAddHiddenSearchItem()%>
</FORM>

<%'******** リロードフォーム(『前へ』『次へ』押下時、回答投稿・修正・削除後にSUBMIT) ********%>
<FORM name="frmReload" action="detail.asp" method="post" target="_self">
	<INPUT type="hidden" name="hidToukouCd"    value="<%= apstrToukouCd%>">
	<INPUT type="hidden" name="hidToukouCdCsv" value="<%= apstrToukouCdCsv%>">
	<INPUT type="hidden" name="hidProcid"      value="<%= apstrtProcid%>">
	<%'前画面の検索条件%>
	<%Call asAddHiddenSearchItem()%>
</FORM>

<%'******** 『修正』フォーム ********%>
<FORM name="frmUpd" action="toukou.asp" method="post" target="_self">
	<INPUT type="hidden" name="hidDispMode"    value="2">
	<INPUT type="hidden" name="hidToukouCd"    value="<%= apstrToukouCd%>">
	<INPUT type="hidden" name="hidProcid"      value="<%= apstrtProcid%>">
	<%'前画面の検索条件%>
	<%Call asAddHiddenSearchItem()%>
</FORM>

<%'******** 『削除』フォーム ********%>
<FORM name="frmDel" action="detail.asp" method="post" target="_self">
	<INPUT type="hidden" name="hidFlgDel"      value="1">
	<INPUT type="hidden" name="hidSeqNo"       value="">
	<INPUT type="hidden" name="hidToukouCd"    value="<%= apstrToukouCd%>">
	<INPUT type="hidden" name="hidToukouCdCsv" value="<%= apstrToukouCdCsv%>">
	<INPUT type="hidden" name="hidProcid"      value="<%= apstrtProcid%>">
	<%'前画面の検索条件%>
	<%Call asAddHiddenSearchItem()%>
</FORM>

</BODY>

<SCRIPT Language="JavaScript">
<!--

// 『修正』ボタン(掲示板)押下処理
function afOnclickUpd(vFlgAnswered)
{
	// サブウィンドウを閉じる
	asWindowChk();
	
	// 回答が存在する場合、確認メッセージ表示
	if (vFlgAnswered == '1') {
		if (confirm("既に回答されています。更新しますか？") == false) {
			return;
		}
	}
	
	// 修正画面へ遷移
	document.frmUpd.submit();
}

// 『修正』ボタン(回答)押下処理
function afOnclickUpd2(vToukouCd, vSeqNo, vKaisou, vFlgAnswered, vProcid)
{
	// サブウィンドウを閉じる
	asWindowChk();
	
	// 回答が存在する場合、確認メッセージ表示
	if (vFlgAnswered == '1') {
		if (confirm("既に回答されています。更新しますか？") == false) {
			return;
		}
	}
	// 回答入力画面を修正モードでポップアップ表示
	afOnclickAns(vToukouCd, vSeqNo, vKaisou, '1' ,vProcid);
}

// 『削除』ボタン押下処理
function afOnclickDel(vSeqNo, vFlgAnswered)
{
	 
	// サブウィンドウを閉じる
	asWindowChk();
	 
//Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示 Mod ++
//
//	// 回答が存在する場合、削除不可
//	if (vFlgAnswered == '1') {
//		alert("既に回答が投稿されているため削除できません。");
//		return;
//	}
//	
//	// 確認メッセージ表示
//	if (confirm("削除しますか？") == false) {
//		return;
//	}
//	
//	// 削除処理実行
//	document.frmDel.hidSeqNo.value = vSeqNo;
//	document.frmDel.submit();

	alert("現在メンテナンス中のため、更新処理できません。\n時間を置いてから再度お試しください。");
	return;
//Rev 18.10.1 削除処理無効・メンテナンス中メッセージ表示 Mod --
}

-->
</SCRIPT>

</HTML>
<%
End Sub
%>

<%
Sub asResultHTML()
'************************************************************************
'*  関数名　　: Sub asResultHTML() 
'*  版数　　　: 001
'*  機能概要　: 結果表示ページへ移動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	If IsEmpty(apintResultCd) Then
		apintResultCd = 99
	End If
%>
<BODY OnLoad="frmMsg.submit();">
<FORM name="frmMsg" action="kekka.asp" method="post" target="_self">
	<%'======== 隠し項目(前画面の検索条件) ========%>
	<INPUT type="hidden" name="resultCd" value="<%= apintResultCd%>">
	<INPUT type="hidden" name="hidProcid"value="<%= apstrtProcid%>">
	<%Call asAddHiddenSearchItem()%>
</FORM>
</BODY>
</HTML>
<%
End Sub
%>