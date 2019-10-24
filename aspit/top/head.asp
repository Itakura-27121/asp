<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 12.2.16 head.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../top/common.asp"-->
<!--#INCLUDE FILE="../top/head_include.asp"-->
<%
'************************************************************************
'*  ファイル名  : head.asp
'*  機能概要    : トップ画面（上部）
'*  備考        : 『portal/default.aspのフレーム上部』に割り当てられているasp
'*              : 処理の実態はhead_include.aspのasHead_Main内
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 10.12.10 未処理ﾃﾞｰﾀ表示対応 by 神田
'*              : Rev 11.1.26  iPad/iPhone対応 by 神田
'*              : Rev 11.5.18  連絡先未登録ﾒｯｾｰｼﾞ表示処理追加 by 池松
'*              : Rev 11.8.9   Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*              : Rev 12.2.16  フレーム無しTOP画面に対応(大部分をhead_include.aspに移行) by 鈴木
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 ファイル説明の整理(※リリース不要) by 吉村
'************************************************************************
    
    apstrHead_FrameFlag = "1"
    
    'DB接続     
    If Not cfConnectDatabase() Then
        Call asTopErrorHTML(99)
        Response.End()
    End If
    
    '主処理
    Call asHead_Main
    
    'DB接続解除
    Call cfCloseDatabase
    
%>
