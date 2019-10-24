<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../tmr270/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	'■変数宣言
	Dim xintKensaku				'検索処理結果
	Dim apintResult
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
	Dim xstrSysDate             '作成日時
	
	Dim xResultTbl()
	Dim xRcdCount
	
	Dim xintFcMode              'FCモード
	Dim xintUnit                '発注分類設定単位
	Dim xlngKigyo				'企業
	Dim apintGyotaiCd				'業態(企業コード含む)
	Dim xintGyotaiCd				'業態
	Dim xintTenpoIndex  		'店舗(INDEX)
	Dim xintTenpoCd       		'店舗(Cd)
	Dim xstrKitenDay            '基点日
	Dim xintMaxCount			'表示件数
	Dim xintHoukou              'ページ方向	
	Dim xintRcdNum              '開始レコード位置
	
	Dim xstrFormat              'フォーマット
	Dim xstrTitleOutPut         'タイトル出力
	Dim xstrOutPutOrder         '出力順
	Dim xstrShokuzaiInfo        '食材情報
	Dim xstrKigyoName           '企業名
	Dim xstrKizyunbi            '基準日	
	Dim apintGyotaiCdTenpoName     '業態名 or 店舗名
	Dim apintGyotaiCdTenpoTani     '発注分類設定単位	
	Dim xstrHacchuName          '発注分類名称
	Dim xstrGyomuKubun          '使用業務区分
	
	Dim xintUpdateFlg           '更新フラグ(0:なし　1:あり)
	Dim xArrStrSiireCode        '仕入先CD(明細表示分)
    Dim xArrStrOutPut           '出力有り(明細表示分)
    Dim xArrStrNextPage         '改ページ有り(明細表示分)
    Dim xintMeisaiCount         '明細件数
    
    Dim xstrHacchuCd
    Dim xintFormat
    Dim xintOutPutOrder
    Dim xintTitleCode
    Dim xintShokuzaiInfo
    Dim xstrKizyunbi2
    Dim xstrGyomu_Or 
    Dim xstrGyomu_Hacchu
    Dim xstrGyomu_Zaiko
    
    Dim xKigyo                  '企業CD
    Dim xintMode                '更新のみモード（1：ON　0：OFF)
    
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName    = cfRequestToCStr("strLogName")
	xintFcMode      = cfRequestToCInt("intFcMode", G_CON_FC_MODE_NORMAL)
	xintUnit        = cfRequestToCInt("intUnit", P_CON_UNIT_GYOTAI)
	xlngKigyo       = cfRequestToCLng("lngKigyo",0)
	xintTenpoIndex  = cfRequestToCInt("intTenpo",0)
	If xintFcMode = G_CON_FC_MODE_SVR Then
        apintGyotaiCd	 = cfRequestToCStr("intGyotai")      '業態コード
    Else    
        apintGyotaiCd	 = cfRequestToCInt("intGyotai", 0)   '業態コード
    End If
	xstrKitenDay    = cfRequestToCStr("strKitenDay")
	xintMaxCount    = cfRequestToCInt("intMaxCount", P_CON_MAXCOUNT_DEFAULT)
	xintHoukou      = cfRequestToCInt("intPageHoukou",0)
    xintRcdNum      = cfRequestToCInt("lngRcdNum",0)
    xstrFormat          = cfRequestToCStrWithBASP("strFormat", objBASP)
    xstrTitleOutPut     = cfRequestToCStrWithBASP("strTitleOutPut", objBASP)
    xstrOutPutOrder     = cfRequestToCStrWithBASP("strOutPutOrder", objBASP)
    xstrShokuzaiInfo    = cfRequestToCStrWithBASP("strShokuzaiInfo", objBASP)
    If xintFcMode = G_CON_FC_MODE_SEE Or xintFcMode = G_CON_FC_MODE_SER OR apstrComType = CON_SIIRE Then
        xstrKigyoName       = cfRequestToCStrWithBASP("strKigyoName", objBASP)
    End If
    xstrKizyunbi        = cfRequestToCStrWithBASP("strKizyunbi", objBASP)
    apintGyotaiCdTenpoName = cfRequestToCStrWithBASP("strGyotaiTenpoName", objBASP)
    apintGyotaiCdTenpoTani = cfRequestToCStrWithBASP("strGyotaiTenpoTani", objBASP)
    xstrHacchuName      = cfRequestToCStrWithBASP("strHacchuName", objBASP)
    xstrGyomuKubun      = cfRequestToCStrWithBASP("strGyomuKubun", objBASP)
    xintUpdateFlg       = cfRequestToCInt("intUpdateFlg",0)
    If xintUpdateFlg = 1 Then
        xArrStrSiireCode    = Split(cfRequestToCStr("strSiireCode_csv"),",")
        xArrStrOutPut       = Split(cfRequestToCStr("strOutPut_csv"),",")
        xArrStrNextPage     = Split(cfRequestToCStr("strNextPage_csv"),",")
        xintMeisaiCount     = cfRequestToCInt("intMeisaiCount",0)
    End IF
    xstrHacchuCd        = cfRequestToCStr("strHacchuCd")
    xintFormat          = cfRequestToCInt("intFormat",0)
    xintOutPutOrder     = cfRequestToCInt("intOutPutOrder",0)
    xintTitleCode       = cfRequestToCInt("intTitleCode",0)
    xintShokuzaiInfo    = cfRequestToCInt("intShokuzaiInfo",0)
    xstrKizyunbi2       = cfRequestToCStr("strKizyunbi2")
    xstrGyomu_Or        = cfRequestToCStr("strGyomu_Or")
    xstrGyomu_Hacchu    = cfRequestToCStr("strGyomu_Hacchu")
    xstrGyomu_Zaiko     = cfRequestToCStr("strGyomu_Zaiko")
    xintMode            = cfRequestToCInt("intMode",0)
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'----------------------------------------------
	'　値設定
	'----------------------------------------------	
	xstrSysDate    = cfSetDatetime() 
	
	'----------------------------------------------
	'　店舗CD取得
	'----------------------------------------------
	'仕入ログイン時は変換無し
	If apstrComType = CON_SIIRE Then
	    xintTenpoCd = xintTenpoIndex	
    ElseIf apstrComType = CON_TENPO Then
    '店舗ログイン時は自店舗コード	    
        xintTenpoCd = aplngTenpoCd
    Else
        '◆設定単位（店舗）選択時
        If xintUnit <> P_CON_UNIT_GYOTAI then	
            If Not(afGetTenpo(xintTenpoCd, xintTenpoIndex, G_CON_TENPO_KBN_ALL)) Then 
	            Response.Clear()
	            Response.Write("err")
		        Response.End
            End If
        Else
            xintTenpoCd = xintTenpoIndex
        End If
    End IF
    
    '-----店舗INDEX値=0の場合、店舗CD=0------------------
    If xintTenpoIndex = 0 Then
        xintTenpoCd = 0
    End If
    
	'----------------------------------------------
	'　企業CD取得
	'----------------------------------------------	
        ' --------------------------------
        ' | ﾛｸﾞｲﾝﾕｰｻﾞ | 企業CD           |
        ' |-----------|------------------|
        ' |  本部     | ﾛｸﾞｲﾝ企業CD      |
        ' |  店舗     | ﾛｸﾞｲﾝ企業CD      |
        ' |  仕入先   | 選択企業CD       |
        ' |  FCジー   | 選択企業CD       |
        ' |  FCザー   | 選択企業CD       |
        ' |  SVR      | 選択店舗の企業CD |
        ' --------------------------------
    xintGyotaiCd = apintGyotaiCd
    If apstrComType = CON_SIIRE OR xintFcMode = G_CON_FC_MODE_SEE OR xintFcMode = G_CON_FC_MODE_SER Then
        xKigyo = xlngKigyo          '選択企業CD:Numeric(8, 0)        
    ElseIf xintFcMode = G_CON_FC_MODE_SVR Then
        If xintUnit = P_CON_UNIT_GYOTAI Then	
            xKigyo      = CLng(Left(apintGyotaiCd,8))
            xintGyotaiCd  = CLng(Right(apintGyotaiCd,4))
        Else
            xKigyo      = CLng(Left(xintTenpoCd,8))
            xintTenpoCd = CLng(Right(xintTenpoCd,4))
        End If   
    Else
        xKigyo = aplngLogonKigyoCd  'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)    
    End If		
    
    '----------------------------------------------
	'　業態CD,業態名称取得（店舗ログイン時）
	'----------------------------------------------
	If apstrComType = CON_TENPO AND xintUnit = P_CON_UNIT_GYOTAI Then
	    If Not(afGetGyotai(xintGyotaiCd,apintGyotaiCdTenpoName)) Then 
            Response.Clear()
            Response.Write("err")
	        Response.End
        End If
	End If
	'----------------------------------------------
	'　店舗名称取得（店舗ログイン時）
	'----------------------------------------------
	If apstrComType = CON_TENPO AND xintUnit = P_CON_UNIT_TENPO Then
	    If Not(afGetTenpoName(apintGyotaiCdTenpoName)) Then 
            Response.Clear()
            Response.Write("err")
	        Response.End
        End If
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_Meisai_Search()
	End Select

'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: 明細表示用データの更新、取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Sub asMain()
    xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
    
    '--------------------------------------------------------
	' 明細表示用データを更新
	'--------------------------------------------------------
	If xintUpdateFlg = 1 Then
	    If Not afMeisai_Update() Then
		    Exit Sub
	    End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	Call asMeisai_Search()
		
End Sub

'************************************************************************
'*  関数名　　: Function afMeisai_Update()
'*  機能概要　: 明細更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Function afMeisai_Update()
    Dim xstrSiireCd     '仕入先コード
    
    afMeisai_Update = false
    
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    objconn.BeginTrans
    
    For xIdx = 0 To xintMeisaiCount
	    Set xParameterList = New ParameterList
	    
	    '--------------------------------------------------------------
        '配送部門は「1xxxxxxxx（xxxx=仕入先CD）」なので右8桁を取得
        xstrSiireCd = CLng(Right(xArrStrSiireCode(xIdx),8))
        '--------------------------------------------------------------
            
        If xintUnit = P_CON_UNIT_GYOTAI Then
        '①業態の場合
            If Ccur(xArrStrSiireCode(xIdx))>100000000 then
		    '(a)配送部門データの場合
			    xSql = "DELETE FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定"
			    xSql = xSql & " WHERE 企業CD=" & xKigyo 
			     xSql = xSql & "  AND 店舗CD=" & xintTenpoCd
			    xSql = xSql & "   AND 配送部門CD=" & xstrSiireCd
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            Set xParameterList = Nothing
		            Exit Function
	            END IF
    			
			    xSql = "INSERT INTO M_配送ｵｰﾀﾞﾌﾞｯｸ指定 (企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
			    xSql = xSql & " VALUES"
			    xSql = xSql & " (" & xKigyo
		        xSql = xSql & "," & xintTenpoCd
		        xSql = xSql & "," & xstrSiireCd
		        xSql = xSql & "," & xArrStrNextPage(xIdx)
		        xSql = xSql & "," & xArrStrOutPut(xIdx)
		        xSql = xSql & ",'" & apstrLogonUserId & "'"
		        xSql = xSql & ",'" & xstrSysDate & "')"
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            Set xParameterList = Nothing
		            Exit Function
	            End If
		    Else
            '(a)仕入先データの場合
                xSql = "DELETE FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
		        xSql = xSql & " WHERE 企業CD=" & xKigyo 
		        xSql = xSql & "   AND 業態CD =" & xintGyotaiCd
		        xSql = xSql & "   AND 仕入先CD=" & xstrSiireCd
        		
    		    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            Set xParameterList = Nothing
		            Exit Function
	            End If
    			   
		        xSql = "INSERT INTO M_業態ｵｰﾀﾞﾌﾞｯｸ出力 (企業CD,業態CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
		        xSql = xSql & " VALUES"
		        xSql = xSql & " (" & xKigyo
		        xSql = xSql & "," & xintGyotaiCd
		        xSql = xSql & "," & xstrSiireCd
		        xSql = xSql & "," & xArrStrNextPage(xIdx)
		        xSql = xSql & "," & xArrStrOutPut(xIdx)
		        xSql = xSql & ",'" & apstrLogonUserId & "'"
		        xSql = xSql & ",'" & xstrSysDate & "')"
        			
		        If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            Set xParameterList = Nothing
		            Exit Function
	            End If
	        End If
		Else  
        '②店舗の場合
            If Ccur(xArrStrSiireCode(xIdx))>100000000 then
		    '(a)配送部門データの場合
			    xSql = "DELETE FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定"
			    xSql = xSql & " WHERE 企業CD=" & xKigyo
			    xSql = xSql & "   AND 店舗CD=" & xintTenpoCd
			    xSql = xSql & "   AND 配送部門CD=" & xstrSiireCd
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            Set xParameterList = Nothing
		            Exit Function
	            End If
    			
			    xSql = "INSERT INTO M_配送ｵｰﾀﾞﾌﾞｯｸ指定 (企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
			    xSql = xSql & " VALUES"
			    xSql = xSql & " (" & xKigyo
		        xSql = xSql & "," & xintTenpoCd
		        xSql = xSql & "," & xstrSiireCd
		        xSql = xSql & "," & xArrStrNextPage(xIdx)
		        xSql = xSql & "," & xArrStrOutPut(xIdx)
		        xSql = xSql & ",'" & apstrLogonUserId & "'"
		        xSql = xSql & ",'" & xstrSysDate & "')"
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            Set xParameterList = Nothing
		            Exit Function
	            End If
		    Else
		    '(b)仕入先データの場合（店舗CD＝0の場合）        
			    if ccur(xintTenpoCd)=0 then
				    xSql = "DELETE FROM M_店舗仕入先選択"
				    xSql = xSql & " WHERE 企業CD=" & xKigyo
				    xSql = xSql & "   AND 店舗CD=" & xintTenpoCd
				    xSql = xSql & "   AND 仕入先CD=" & xstrSiireCd
    			
				    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                objConn.RollbackTrans
		                Set xParameterList = Nothing
		                Exit Function
	                End If

				    xSql = "INSERT INTO M_店舗仕入先選択 (企業CD,店舗CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
				    xSql = xSql & " VALUES"
				    xSql = xSql & " (" & xKigyo
		            xSql = xSql & "," & xintTenpoCd
		            xSql = xSql & "," & xstrSiireCd
		            xSql = xSql & "," & xArrStrNextPage(xIdx)
		            xSql = xSql & "," & xArrStrOutPut(xIdx)
		            xSql = xSql & ",'" & apstrLogonUserId & "'"
		            xSql = xSql & ",'" & xstrSysDate & "')"
    			
				    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                objConn.RollbackTrans
		                Set xParameterList = Nothing
		                Exit Function		                
	                End If
			    Else
			    '(c)仕入先データの場合（店舗CD≠0の場合）				
				    xSql = "UPDATE M_店舗仕入先選択 SET "
				    xSql = xSql & " OB表改ﾍﾟｰｼﾞ有無=" & xArrStrNextPage(xIdx)
				    xSql = xSql & ",OB表出力有無=" & xArrStrOutPut(xIdx)
				    xSql = xSql & ",ﾕｰｻﾞID='" & apstrLogonUserId & "'"
				    xSql = xSql & ",更新日付='" & xstrSysDate & "'"
				    xSql = xSql & " WHERE 企業CD=" & xKigyo
				    xSql = xSql & "   AND 店舗CD=" & xintTenpoCd
				    xSql = xSql & "   AND 仕入先CD=" & xstrSiireCd
    			
				    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                objConn.RollbackTrans
		                Set xParameterList = Nothing
		                Exit Function
	                End If
			    End If
		    End If
		End If
	Next 
    
    objConn.CommitTrans
    afMeisai_Update = true
    
End Function

'************************************************************************
'*  関数名　　: Sub asMeisai_Search()
'*  機能概要　: 明細検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Sub asMeisai_Search()    
	    
	Set xParameterList = New ParameterList	
	
	xSql = ""	
	'◆「業態」選択時
	If xintUnit = P_CON_UNIT_GYOTAI Then
	    '配送部門の追加により付け加え--------------------------------------------
	    xSql = xSql & " SELECT 仕入先CD,仕入先略称,改ページ有無,出力有無 "	         
	    xSql = xSql & " FROM( "
	    '-----------------------------------------------------------------------
	    xSql = xSql & " SELECT "
	    xSql = xSql & "     M_企業仕入先.仕入先CD,"
	    xSql = xSql & "     M_企業仕入先.仕入先略称,"
	    xSql = xSql & "     ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表改ﾍﾟｰｼﾞ有無, 1) 改ページ有無,"
	    xSql = xSql & "     ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表出力有無, 1) 出力有無"
	    '配送部門の追加により付け加え--------------------------------------------
	    If apstrComType = CON_TENPO Then
	        xSql = xSql & "    ,M_店舗仕入先選択.優先順位 "
	    End If
	    '-----------------------------------------------------------------------
	    xSql = xSql & " FROM M_企業仕入先"
	    xSql = xSql & "     LEFT JOIN("
	    xSql = xSql & "         SELECT *"
	    xSql = xSql & "         FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
	    xSql = xSql & "         WHERE 企業CD IN (?)"
	    Call xParameterList.AddNumeric(xKigyo, 8, 0)    '企業CD…Numeric(8, 0)	    
	    xSql = xSql & "          AND  M_業態ｵｰﾀﾞﾌﾞｯｸ出力.業態CD IN (" & xintGyotaiCd & ")"    '選択業態CD
	    xSql = xSql & "     ) M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK"
	    xSql = xSql & "     ON  M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.仕入先CD = M_企業仕入先.仕入先CD"
	    xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.企業CD = M_企業仕入先.企業CD"    	
	    '〓ログインユーザが「店舗」の場合JOIN〓
	    If apstrComType = CON_TENPO Then
	        xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	        xSql = xSql & " ON  M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	        xSql = xSql & " AND M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	    End If
	    
        '【 WHERE 】
	    '〓ログインユーザが「仕入先」の取得条件〓
	    If apstrComType = CON_SIIRE Then
	        xSql = xSql & " WHERE M_企業仕入先.仕入先CD = ?"	            
	        xSql = xSql & "  AND M_企業仕入先.企業CD = ?"
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
	        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)             '選択企業CD…Numeric(8, 0)
	    Else
	    '〓ログインユーザが「仕入先」以外の取得条件〓
	        xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
	        Call xParameterList.AddNumeric(xKigyo, 8, 0)                '企業CD…Numeric(8, 0)
	        '〓ログインユーザが「店舗」の場合のみ追加〓
	        If apstrComType = CON_TENPO Then
	            xSql = xSql & "  AND M_店舗仕入先選択.店舗CD = ?"
	            Call xParameterList.AddNumeric(aplngTenpoCd, 8, 0)      'ログオン店舗CD:Numeric(8, 0)
	        End If
	    End If
	    	    
	    '【 UNION 】	    	    
	    '◆ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」以外の場合、配送部門をUNIONする
	    If apstrComType <> CON_SIIRE Then
            xSql = xSql & " UNION SELECT 100000000+WK_配送食材.配送部門CD,'(配送)'+WK_配送.店舗名称"
            xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
            xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
            '配送部門の追加により付け加え--------------------------------------------
	        If apstrComType = CON_TENPO Then
                xSql = xSql & ",9999"
            End If
            '------------------------------------------------------------------------
            xSql = xSql & " FROM (SELECT 企業CD,配送部門CD FROM M_企業食材 WHERE 企業CD in(" & xKigyo & ") AND 配送部門CD <>0 "
            xSql = xSql & " AND EXISTS( SELECT * FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD=M_企業食材.企業CD AND 食材CD=M_企業食材.企業食材CD "
            If xintGyotaiCd <> "0" Then
                xSql = xSql & " AND 業態CD=" & CInt(xintGyotaiCd)
            End If
            xSql = xSql & " ) GROUP BY 企業CD,配送部門CD ) WK_配送食材"
            xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
            xSql = xSql & " ON WK_配送食材.企業CD=WK_配送.企業CD"
            xSql = xSql & " AND WK_配送食材.配送部門CD=WK_配送.店舗CD"
            xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD=0) WK_OB出力"
            xSql = xSql & " ON WK_配送.企業CD=WK_OB出力.企業CD"
            xSql = xSql & " AND WK_OB出力.店舗CD=0"
            xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"				
		End If
		
		'配送部門の追加により付け加え--------------------------------------------
	    xSql = xSql & " ) as 業態 "
	        
	    '【 ORDER BY 】
	    '〓ログインユーザが「店舗」の場合の並び順〓
	    If apstrComType = CON_TENPO Then
	        xSql = xSql & " ORDER BY 業態.優先順位, 業態.仕入先CD"
	    Else
	    '〓ログインユーザが「店舗」以外の場合の並び順〓
	        xSql = xSql & " ORDER BY 業態.仕入先CD"
	    End If	    
    
	Else
	'◆「店舗」選択時
	    xSql = xSql & " SELECT "
	    xSql = xSql & "     M_企業仕入先.仕入先CD,"
	    xSql = xSql & "     M_企業仕入先.仕入先略称,"
	    xSql = xSql & "     M_店舗仕入先選択.OB表改ﾍﾟｰｼﾞ有無,"
	    xSql = xSql & "     M_店舗仕入先選択.OB表出力有無"
	    xSql = xSql & " FROM M_企業仕入先"	    
	    '〓店舗選択なしの場合〓
	    If CLng(Left(xintTenpoIndex,1)) = 0 Then
    	    xSql = xSql & " LEFT JOIN("
    	    If apstrComType <> CON_TENPO Then
    	        xintTenpoCd = "0"
    	    Else
    	        xintTenpoCd = aplngTenpoCd
    	    End If
    	Else
    	'〓店舗選択ありの場合〓
    	    xSql = xSql & " INNER JOIN("
    	End If  
        xSql = xSql & " SELECT *"
        xSql = xSql & " FROM  M_店舗仕入先選択"
	    xSql = xSql & " WHERE 企業CD = ?"
	    Call xParameterList.AddNumeric(xKigyo, 8, 0)    '企業CD…Numeric(8, 0)
        xSql = xSql & " AND 店舗CD IN (" & xintTenpoCd & ")"
        xSql = xSql & " ) M_店舗仕入先選択"
        xSql = xSql & " ON  M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
        xSql = xSql & " AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
        
        '【 WHERE 】
        xSql = xSql & " WHERE"
        '〓ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」の場合〓
        If apstrComType = CON_SIIRE Then	            
            xSql = xSql & " M_企業仕入先.仕入先CD = ?"              
    	    xSql = xSql & " AND M_企業仕入先.企業CD = ?"
    	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    	    Call xParameterList.AddNumeric(xlngKigyo, 8, 0)             '選択企業CD…Numeric(8, 0)    	
    	Else
    	'〓ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」以外の場合〓
	        xSql = xSql & " M_企業仕入先.企業CD = ?"
	        Call xParameterList.AddNumeric(xKigyo, 8, 0)    '企業CD…Numeric(8, 0)
	        '〓店舗選択ありの場合のみ〓
	        If xintTenpoCd <> "0" Then
	            xSql = xSql & " AND M_店舗仕入先選択.店舗CD = (" & xintTenpoCd & ")"
	        End If
	    End If
        
        '【 UNION 】	    	    
	    '◆ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」以外の場合、配送部門をUNIONする
	    If apstrComType <> CON_SIIRE Then
            '①店舗選択なしの場合
            If xintTenpoCd = "0" Then
				xSql = xSql & " UNION SELECT 100000000+WK_配送.店舗CD,'(配送)'+WK_配送.店舗名称"
				xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
				xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"  
				xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & xintTenpoCd & ") WK_OB出力"
				xSql = xSql & " ON WK_配送.企業CD=WK_OB出力.企業CD"
				xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
				xSql = xSql & " WHERE IsNull(WK_配送.店舗CD,0)<>0"
			Else				
				xSql = xSql & " UNION SELECT 100000000+WK_配送.店舗CD,'(配送)'+WK_配送.店舗名称"
				xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
				xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
				xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & xintTenpoCd & " AND 店舗区分<>2) M_店舗"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
				xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
				xSql = xSql & " INNER JOIN M_配送店舗設定"
				xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
				xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
				xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD =" & xintTenpoCd & ") WK_OB出力"
				xSql = xSql & " ON M_店舗.企業CD=WK_OB出力.企業CD"
				xSql = xSql & " AND M_店舗.店舗CD=WK_OB出力.店舗CD"
				xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
				xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
				xSql = xSql & " UNION SELECT 100000000+WK_配送食材.配送部門CD,'(配送)'+WK_配送.店舗名称"
				xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
				xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
				xSql = xSql & " FROM (SELECT 企業CD,配送部門CD FROM M_企業食材 WHERE 企業CD in(" & xKigyo & ") AND 配送部門CD<>0 AND 配送部門CD<>" & xintTenpoCd
				xSql = xSql & "       GROUP BY 企業CD,配送部門CD) WK_配送食材"
				xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD=" & xintTenpoCd & " AND 店舗区分<>2) WK_店舗"
				xSql = xSql & " ON WK_配送食材.企業CD=WK_店舗.企業CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD in(" & xKigyo & ") AND 店舗区分=2) WK_配送"
				xSql = xSql & " ON WK_配送食材.企業CD=WK_配送.企業CD"
				xSql = xSql & " AND WK_配送食材.配送部門CD=WK_配送.店舗CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD in(" & xKigyo & ") AND 店舗CD=" & xintTenpoCd & ") WK_OB出力"
				xSql = xSql & " ON WK_店舗.企業CD=WK_OB出力.企業CD"
				xSql = xSql & " AND WK_店舗.店舗CD=WK_OB出力.店舗CD"
				xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
				xSql = xSql & " WHERE IsNull(WK_配送.店舗CD,0)<>0"
			End If
		End If
	End If
	
	'■SQL実行           
    apintResult = cfMkSearchTbl_Param(xSql, xParameterList, xintHoukou, xintMaxCount, xintRcdNum, xRcdCount, xResultTbl, "asMeisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
        xintKensaku = P_CON_MEISAI_KENSAKU_ERROR        
    Case SQL_DATA_NONE
        xintKensaku = P_CON_MEISAI_KENSAKU_NONE        
    Case Else
        xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
    End Select
    
    Set xParameterList = Nothing
End Sub
%>

<%
Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	If xintFcMode = G_CON_FC_MODE_SVR Then
	    xSql = xSql & " RIGHT('00000000' + convert(varchar,[企業CD] ),8) + RIGHT('0000' + convert(varchar,[店舗CD]), 4) "
	Else
	    xSql = xSql & " [店舗CD]"
	End If
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, xstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next
		
		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
		    xstrBumonNm = xTempTbl(1, 0)
		End If
		afGetTenpo = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>

<%
Function afGetGyotai(ByRef rSelectCd, ByRef rSelectName)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 業態CDを取得
'*  引数        : ByRef rSelectCd    : 業態CD(OUT)
'*  引数        : ByRef rSelectName  : 業態名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetGyotai = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "	
	xSql = xSql & " [M_店舗].[業態CD],[M_業態].[業態名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_業態]"
	xSql = xSql & " ON M_店舗.企業CD = M_業態.企業CD "
	xSql = xSql & " AND M_店舗.業態CD = M_業態.業態CD"
	xSql = xSql & " WHERE M_店舗.企業CD = ?"
	xSql = xSql & " AND M_店舗.店舗CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          'ﾛｸﾞｲﾝ店舗CD…Numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGyotai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
    		    rSelectName = xTempTbl(1,0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
    		    rSelectName = rSelectName & "," & xTempTbl(1, xIdx)
		    End If
		Next
		afGetGyotai = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>
<%
Function afGetTenpoName(ByRef rSelectName)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗名を取得
'*  引数        : ByRef rSelectCd    : 業態CD(OUT)
'*  引数        : ByRef rSelectName  : 業態名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpoName = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "	
	xSql = xSql & " [M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"
	xSql = xSql & " WHERE M_店舗.企業CD = ?"
	xSql = xSql & " AND M_店舗.店舗CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          'ﾛｸﾞｲﾝ店舗CD…Numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectName = xTempTbl(0, 0)
		    Else
    		    rSelectName = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next
		afGetTenpoName = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>
<%
'検索処理結果HTMLを作成
Sub asCreateHtml_Meisai_Search()
    
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

	'xintMaxCount           'データ表示件数
	'xintRcdNum             'データレコード位置（指定ページNo）
	'xRcdCount              'データ数
	'xintKensaku            'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	
' 現在ページ
	xPage = xintRcdNum/xintMaxCount + 1
' 総ページ数
	xPageMax = (xRcdCount + xintMaxCount - 1) \ xintMaxCount
' ボタン表示制御
	If apintResult = BUTTON_BACK Or apintResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintResult = BUTTON_NEXT Or apintResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<%
'--------------------------------------------------
' 検索条件表示部
'--------------------------------------------------
%>
<div id="idDisplayJyoken" class="divKensakuFrame" style="width:800px;">
	<table style="width:100%;">
	<colgroup>
		<col width="110px" />
		<col width="10px" />
		<col width="320px" />
		<col width="80px" />
		<col width="10px" />
		<col width="260px" />
	</colgroup>	
	<tr>
		<td class="cell_left">フォーマット</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrFormat %></td>
		<td class="cell_left">タイトル出力</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrTitleOutPut %></td>
	</tr>
	<tr>
		<td class="cell_left">出力順</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrOutPutOrder %></td>
		<td class="cell_left">食材情報</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrShokuzaiInfo %></td>
	</tr>	
	<tr>	    
	<%'◆ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」or「FCジー」or「FCザー」の場合
       If apstrComType = CON_SIIRE OR xintFcMode = G_CON_FC_MODE_SEE OR xintFcMode = G_CON_FC_MODE_SER Then %>
		<td class="cell_left">企業名</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrKigyoName %></td>
	    <td class="cell_left"></td>
	    <td class="cell_left"></td>
	    <td class="cell_left"></td>
	<% End If %>			
	</tr>
	<tr>
	    <td class="cell_left">発注分類設定単位</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=apintGyotaiCdTenpoTani %></td>
		<td class="cell_left"><%= cfIIf(xintUnit = P_CON_UNIT_GYOTAI,"業態名","店舗名") %></td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=apintGyotaiCdTenpoName %></td>
	</tr>
	<tr>
		<td class="cell_left">発注分類名称</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrHacchuName %></td>
		<td class="cell_left">基準日</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrKizyunbi %></td>
	</tr>	
	<% If xstrGyomuKubun <> "" Then %>
	<tr>
		<td class="cell_left">使用業務区分</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrGyomuKubun %></td>
	    <td class="cell_left"></td>
	    <td class="cell_left"></td>
	    <td class="cell_left"></td>
	</tr>
	<% End If %>	
	</table>
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisaiMain" class="divMeisaiMain">
<form name="frmMeisai" id="idFrmMeisai">
<div id="divPageButtons">
	<table style="margin-top:5px">
	<tr>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			onclick="asPageButton(this.id);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageButton(this.id);"/>
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asPageChange(this.value);">
			<% If xRcdCount > 0 Then %>
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = xRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageButton(this.id);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageButton(this.id);"/>
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asKensuChange();">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td>
		    <img class="img_button" name="imgPreview" src="<%= G_CON_IMG_ICON_SELECT_SIIRE_PREVIEW %>" />
		</td>
	</tr>
	</table>
</div>

<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<colgroup>
	<col width="*">
	<col width="100px">
	<col width="100px">
</colgroup>
<tr>
	<td class="common_search_cell_header cell_center">
		仕入先名
	</td>
	<td class="common_search_cell_header cell_center">
		出力有
	</td>
	<td class="common_search_cell_header cell_center">
		改ページ有
	</td>
</tr>
<%
For xIdx = 0 To Ubound(xResultTbl, 2)%>
	<tr>
	    <td class="cell_field"><!--仕入先略称-->
	        <%= xResultTbl(P_CON_MEISAI_SIIRENAME,xIdx) %>
	    </td>	    
	    <td class="cell_field cell_center"><!--出力-->	        
	        <input type="checkbox" id="chkOutPut_<%= xIdx %>" <%= cfIIf(xResultTbl(P_CON_MEISAI_OUTPUT,xIdx) = "0" , "", "checked") %>/>
	    </td>
	    <td class="cell_field cell_center"><!--改ページ-->	        
	        <input type="checkbox" id="chkKaiPage_<%= xIdx %>" <%= cfIIf(xResultTbl(P_CON_MEISAI_KAIPAGE,xIdx) = "0", "", "checked") %>/>
	    </td>
	    <!--仕入先コード-->
	    <input type="hidden" id="siireCode_<%= xIdx %>" value="<%= xResultTbl(P_CON_MEISAI_SIIRECODE,xIdx) %>" />
	</tr>
<% Next %>
</table>
</form>
</div>

<div>
<!--ページ切替関連-->
<input type="hidden" id="hidRcdNum"  name="hidRcdNum"  value="<%=xintRcdNum%>">                 <!--検索開始位置（Ajax受け渡し) -->
<input type="hidden" id="hidMaxPage" name="hidMaxPage" value="<%=xPageMax%>">                   <!--最大ページ数-->
<input type="hidden" id="hidShowCnt" name="hidShowCnt" value="<%=Ubound(xResultTbl, 2)%>">      <!--表示中の件数-->

<!--検索条件-->
<input type="hidden" id="hidFcMode"         value="<% = xintFcMode %>" />            <!--FCモード-->
<input type="hidden" id="hidUnit"           value="<% = xintUnit %>" />              <!--発注分類設定単位（店舗ログイン時以外）-->
<input type="hidden" id="hidlngKigyo"       value="<% = xlngKigyo %>" />             <!--選択企業CD（仕入先ログイン時）-->
<input type="hidden" id="hidGyotai"         value="<% = apintGyotaiCd %>" />            <!--選択業態CD-->
<input type="hidden" id="hidTenpo"          value="<% = xintTenpoIndex %>" />        <!--選択店舗CD（店舗ログイン時以外）（※仕入ログイン時以外はINDEX値）-->
<input type="hidden" id="hidKitenDay"       value="<% = xstrKitenDay %>" />          <!--基点日-->
<input type="hidden" id="hidFormat"         value="<% = xstrFormat %>" />            <!--フォーマット-->
<input type="hidden" id="hidOutPutTitle"    value="<% = xstrTitleOutPut %>" />       <!--タイトル出力-->
<input type="hidden" id="hidOutPutOrder"    value="<% = xstrOutPutOrder %>" />       <!--出力順-->
<input type="hidden" id="hidShokuzaiInfo"   value="<% = xstrShokuzaiInfo %>" />      <!--食材情報-->
<input type="hidden" id="hidKigyoName"      value="<% = xstrKigyoName %>" />         <!--企業名-->
<input type="hidden" id="hidKizyunbi"       value="<% = xstrKizyunbi %>" />          <!--基準日-->
<input type="hidden" id="hidGyotaiTenpoName"value="<% = apintGyotaiCdTenpoName %>" />   <!--業態名 or 店舗名-->
<input type="hidden" id="hidGyotaiTenpoTani"value="<% = apintGyotaiCdTenpoTani %>" />   <!--発注分類設定単位-->
<input type="hidden" id="hidHacchuName"     value="<% = xstrHacchuName %>" />        <!--発注分類名-->
<input type="hidden" id="hidGyomuKubun"     value="<% = xstrGyomuKubun %>" />        <!--使用業務区分-->

<input type="hidden" id="hidHacchuCode"     value="<% = xstrHacchuCd %>" />          <!--発注分類コード-->
<input type="hidden" id="hidintFormat"      value="<% = xintFormat %>" />            <!--フォーマット-->
<input type="hidden" id="hidintOutPutOrder" value="<% = xintOutPutOrder %>" />       <!--出力順-->
<input type="hidden" id="hidintTitleCode"   value="<% = xintTitleCode %>" />         <!--ﾀｲﾄﾙｺｰﾄﾞ-->
<input type="hidden" id="hidintShokuzaiInfo"value="<% = xintShokuzaiInfo %>" />      <!--食材情報-->
<input type="hidden" id="hidstrKizyunbi2"   value="<% = xstrKizyunbi2 %>" />         <!--基準日-->
<input type="hidden" id="hidstrGyomu_Or"    value="<% = xstrGyomu_Or %>" />          <!--発注・在庫で使用-->
<input type="hidden" id="hidstrGyomu_Hacchu"value="<% = xstrGyomu_Hacchu %>" />      <!--発注でのみ使用-->
<input type="hidden" id="hidstrGyomu_Zaiko" value="<% = xstrGyomu_Zaiko %>" />        <!--在庫でのみ使用-->
	    
</div>

<%
End Sub
%>