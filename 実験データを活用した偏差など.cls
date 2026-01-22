VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)

    Dim intR As Integer                             '行番号
    Dim intREnd As Integer                          '末尾行番号
    Dim dblN() As Double                            '実験回数
    Dim dblX() As Double                            '長さx
    Dim dblXAve As Double                           '長さの平均
    Dim dblXSum As Double                           '長さの合計
    Dim dblHensa As Double                          '偏差
    Dim dblNijoHensa As Double                      '二乗偏差
    Dim dblNijoHensaSum As Double                   '二乗偏差の合計
    Dim dblHyoujunHensa As Double                   '標準偏差
    Dim dblHyoujunHensaAve As Double                '平均値の標準偏差
    
    '末尾行番号
    intREnd = Range("A" & Rows.Count).End(xlUp).Row
    
    '配列の再定義
    ReDim dblN(2 To intREnd) As Double
    ReDim dblX(2 To intREnd) As Double
    
    '実験回数と長さの値を2個の1次元配列に代入
    For intR = 2 To intREnd
        dblN(intR) = Cells(intR, "A").Value
        dblX(intR) = Cells(intR, "B").Value
            'xの合計値を計算する
            dblXSum = dblXSum + dblX(intR)
    Next intR
    
    'xの平均値
    dblXAve = dblXSum / dblN(intREnd)
    
    '二乗偏差の合計値を計算する
    For intR = 2 To intREnd
        dblNijoHensaSum = dblNijoHensaSum + (dblX(intR) - dblXAve) ^ 2
    Next intR
    
    '標準偏差の計算
    dblHyoujunHensa = (dblNijoHensaSum / (dblN(intREnd) - 1)) ^ 0.5
    
    '平均値の標準偏差
    dblHyoujunHensaAve = dblHyoujunHensa / dblN(intREnd) ^ 0.5
    
    '偏差 , 二乗偏差を表示する
    For intR = 2 To intREnd
        
    '偏差の計算
    dblHensa = dblX(intR) - dblXAve
        
    '二乗偏差の計算
    dblNijoHensa = (dblHensa) ^ 2
        
    'ワークシート上に偏差と二乗偏差の表示
    Cells(intR, "C").Value = dblHensa
    Cells(intR, "D").Value = dblNijoHensa
    
    Next intR
    
    '平均値の表示
    Range("E1").Value = Format(dblXAve, "平均値 = #0.000")
    
    '標準偏差の表示
    Range("E2").Value = Format(dblHyoujunHensa, "標準偏差 = #0.000")
    
    '平均値の標準偏差の表示
    Range("E3").Value = Format(dblHyoujunHensaAve, "平均値の標準偏差 = #0.000")
    
    'メニューの非表示
    Cancel = True
    
End Sub



