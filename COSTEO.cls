VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'******************** VARIABLES GLOBALES ********************
Dim bWrite As Boolean, _
    capturar, filaRef, escribirClave, encontrarClave
Dim filaD As Integer, Ref, contFila, contFila2
Dim hoja As String, _
    libro
Dim Palabras() As String
Dim wbDestino As Excel.Workbook, wbCosteo, wbBaseDatos
Dim wsOrigen As Excel.Worksheet, wsTiempo As Excel.Worksheet, _
    wsDestino As Excel.Worksheet, wsBaseDatos As Excel.Worksheet
        
'Variables para DOMINO
Dim claveDom As String, medidaDom
Dim contadorDom As Integer, gr_m2, consumoDom, tintaDom, flushDom

'Variables para AREA POR MILLAR
Dim largo As String, anchoMat
Dim rep As Integer


'*******************************evento CAPTURAR*******************************

Private Sub bCaptura_Click()
 
 On Error GoTo 3
 
    'Indicar las hojas de origen del libro(costeo)
    Set wsOrigen = Worksheets("Margen y Comisión")
    Set wbCosteo = ThisWorkbook
    
    'inicializar datos
    filaD = 1
    bWrite = False
    
    'ESCRIBIR DATOS SEGUN COLUMNA (ENCUENTRA LA FILA VACIA EN ORIGEN)
    
    'PEDIDO                CD   FD   FO  CO
    Call writeCeldaColumna(1, filaD, 3, 11, bWrite, wsDestino, wsOrigen)  'columna y fila destino,columna y fila origen,hoja destino y hoja origen
        
    If capturar = True Then   ' Si se produce un error al escribir, no se hacen mas llamadas
                              
        'CLAVE               '(columnaD,filaD,filaO,columnaO...)
        Call writeCeldaColumna(2, filaD, 4, 11, bWrite, wsDestino, wsOrigen)
        'TINTAS
        Call writeCeldaColumna(3, filaD, 17, 2, bWrite, wsDestino, wsOrigen)
        'TIPO DE CAMBIO
        Call writeCeldaColumna(4, filaD, 30, 9, bWrite, wsDestino, wsOrigen)
        'PRECIO
        Call writeCeldaColumna(5, filaD, 18, 2, bWrite, wsDestino, wsOrigen)
        'MTS TOTALES
        Call writeCeldaColumna(6, filaD, 11, 8, bWrite, wsDestino, wsOrigen)
        'CANT. SOLICITADA
        Call writeCeldaColumna(7, filaD, 16, 2, bWrite, wsDestino, wsOrigen)
        'ETQ. BUENAS
        Call writeCeldaColumna(8, filaD, 12, 8, bWrite, wsDestino, wsOrigen)
        'ETQ. MALAS
        Call writeCeldaColumna(9, filaD, 13, 8, bWrite, wsDestino, wsOrigen)
        '%DESPERDICIO
        Call writeCeldaColumna(10, filaD, 14, 8, bWrite, wsDestino, wsOrigen)
        'PREPARACION
        Call writeCeldaColumna(11, filaD, 20, 12, bWrite, wsDestino, wsOrigen)
        'CAMBIOS DE CINTA
        Call writeCeldaColumna(12, filaD, 22, 12, bWrite, wsDestino, wsOrigen)
        'TIEMPO REAL DE F
        Call writeCeldaColumna(16, filaD, 15, 8, bWrite, wsDestino, wsOrigen)
        'TIEMPO ESTANDAR DE F
        Call writeCeldaColumna(17, filaD, 16, 8, bWrite, wsDestino, wsOrigen)
        'COSTO DIRECTO ESTANDAR
        Call writeCeldaColumna(18, filaD, 23, 2, bWrite, wsDestino, wsOrigen)
        'COSTO DIRECTO
        Call writeCeldaColumna(19, filaD, 23, 8, bWrite, wsDestino, wsOrigen)
        'COSTO INDIRECTO ESTANDAR
        Call writeCeldaColumna(20, filaD, 24, 2, bWrite, wsDestino, wsOrigen)
        'COSTO INDIRECTO
        Call writeCeldaColumna(21, filaD, 24, 8, bWrite, wsDestino, wsOrigen)
        'COSTO TOTAL ESTANDAR
        Call writeCeldaColumna(22, filaD, 25, 2, bWrite, wsDestino, wsOrigen)
        'COSTO TOTAL
        Call writeCeldaColumna(23, filaD, 25, 8, bWrite, wsDestino, wsOrigen)
        'FACTURACION
        Call writeCeldaColumna(24, filaD, 28, 2, bWrite, wsDestino, wsOrigen)
        'FACTURACION TOTAL
        Call writeCeldaColumna(25, filaD, 28, 8, bWrite, wsDestino, wsOrigen)
        'UTILIDAD ESTANDAR
        Call writeCeldaColumna(26, filaD, 30, 2, bWrite, wsDestino, wsOrigen)
        'UTILIDAD
        Call writeCeldaColumna(27, filaD, 30, 8, bWrite, wsDestino, wsOrigen)
        '% UTILIDAD ESTANDAR
        Call writeCeldaColumna(28, filaD, 31, 2, bWrite, wsDestino, wsOrigen)
        '% UTILIDAD
        Call writeCeldaColumna(29, filaD, 31, 8, bWrite, wsDestino, wsOrigen)
        'MAQUINA
        Call writeCeldaColumna(30, filaD, 5, 11, bWrite, wsDestino, wsOrigen)
        
        'OPERADORES:
        '#1
        Call writeCeldaColumna(31, filaD, 8, 11, bWrite, wsDestino, wsOrigen)
        '#2
        Call writeCeldaColumna(36, filaD, 8, 12, bWrite, wsDestino, wsOrigen)
        '#3
        Call writeCeldaColumna(41, filaD, 8, 13, bWrite, wsDestino, wsOrigen)
        
        '% DE DESPERD. POR OPERADOR:
        '#1
        Call writeCeldaColumna(33, filaD, 9, 11, bWrite, wsDestino, wsOrigen)
        '#2
        Call writeCeldaColumna(38, filaD, 9, 12, bWrite, wsDestino, wsOrigen)
        '#3
        Call writeCeldaColumna(43, filaD, 9, 13, bWrite, wsDestino, wsOrigen)
        
        'COSTO DIRECTO POR OPERADOR:
        '#1
        Call writeCeldaColumna(35, filaD, 11, 11, bWrite, wsDestino, wsOrigen)
        '#2
        Call writeCeldaColumna(40, filaD, 11, 12, bWrite, wsDestino, wsOrigen)
        '#3
        Call writeCeldaColumna(45, filaD, 11, 13, bWrite, wsDestino, wsOrigen)
        
        'PROBLEMA PRINCIPAL         '(columnaD,filaD,filaO,columnaO...)
        Call writeCeldaColumna(46, filaD, 13, 11, bWrite, wsDestino, wsOrigen)
        
        'DESCRIPCION
        Call writeCeldaColumna(47, filaD, 15, 11, bWrite, wsDestino, wsOrigen)
        
        'COMENTARIOS
        Call writeCeldaColumna(60, filaD, 17, 11, bWrite, wsDestino, wsOrigen)
        
        'M2
        Call writeCeldaColumna(61, filaD, 11, 9, bWrite, wsDestino, wsOrigen)
        
        'CONCEPTOS DE TIEMPOS MUERTOS
        'Celda 1 de 6
        Call writeCeldaColumna(48, filaD, 26, 10, bWrite, wsDestino, wsOrigen)
        Call writeCeldaColumna(49, filaD, 26, 12, bWrite, wsDestino, wsOrigen)
        
        'Celda 2 de 6
        Call writeCeldaColumna(50, filaD, 27, 10, bWrite, wsDestino, wsOrigen)
        Call writeCeldaColumna(51, filaD, 27, 12, bWrite, wsDestino, wsOrigen)
        
        'Celda 3 de 6
        Call writeCeldaColumna(52, filaD, 28, 10, bWrite, wsDestino, wsOrigen)
        Call writeCeldaColumna(53, filaD, 28, 12, bWrite, wsDestino, wsOrigen)
        
        'Celda 4 de 6
        Call writeCeldaColumna(54, filaD, 29, 10, bWrite, wsDestino, wsOrigen)
        Call writeCeldaColumna(55, filaD, 29, 12, bWrite, wsDestino, wsOrigen)
        
        'Celda 5 de 6
        Call writeCeldaColumna(56, filaD, 30, 10, bWrite, wsDestino, wsOrigen)
        Call writeCeldaColumna(57, filaD, 30, 12, bWrite, wsDestino, wsOrigen)
        
        'Celda 6 de 6
        Call writeCeldaColumna(58, filaD, 31, 10, bWrite, wsDestino, wsOrigen)
        Call writeCeldaColumna(59, filaD, 31, 12, bWrite, wsDestino, wsOrigen)
        
        'Suma en el archivo externo la cantidad de pedidos costeados
        If wsDestino.Cells(35, "BT") = "" Then
            wsDestino.Cells(35, "BT") = 0   'Se asegura de iniciar el contador en 0 cuando no haya valor numerico
        End If
        
        wsDestino.Cells(35, "BT") = wsDestino.Cells(35, "BT") + wsOrigen.Cells(3, "l")
        
        '**AL TERMINAR DE PASAR LOS REGISTROS A ARCHIVO DESTINO
        
        'Escribe la clave en base de datos
        Call Cap_BaseDatos
        
        '**GUARDA ARCHIVO EXTERNO Y DE BASES DE DATOS
        wbDestino.Save
        wbBaseDatos.Save
        
        '**REGRESA A ARCHIVO COSTEO
        wbCosteo.Activate   'modificar segun nombre del archivo de captura.
        
       'MENSAJE DE CONFIRMACION DE CAPTURA
        MsgBox "¡ " & wsOrigen.Cells(3, "l") & " PEDIDOS CAPTURADOS CORRECTAMENTE! ", vbInformation
        
       'LIMPIAR DATOS DEL REGISTRO ANTERIOR Y REINICIAR FORMULAS
        Call limpiar
        
   End If
    
    Exit Sub
    
3:  If Err.Number Then Call Error(3)

End Sub

'*******************************evento ESCRIBIR EN CAPTURA Y BUSCAR REFERENCIA*******************************

Sub writeCeldaColumna(columnaD As Integer, filaD As Integer, filaO As Integer, columnaO As Integer, bWrite As Boolean, wsDestino As Worksheet, wsOrigen As Worksheet)

 On Error GoTo 2
    
    'Buscar en destino la ultima fila vacia (solo una vez por captura)
    
    Do While bWrite = False
                            
        If Trim(wsDestino.Cells(filaD, columnaD)) = "" Then
            bWrite = True
        Else
            filaD = filaD + 1
        End If
        
    Loop
    
    'Escribe el valor en destino
    wsDestino.Cells(filaD, columnaD) = wsOrigen.Cells(filaO, columnaO)
    
    Exit Sub
    
2:  If Err.Number Then Call Error(2)

End Sub

'*******************************Funcion ESCRIBIR en Base de Datos*******************************

Sub Cap_BaseDatos()
  
  If Range("k4") <> "" Then
    
    'Capturar datos de clave si no existe
    contFila = 2
    escribirClave = True
                        
    Do While escribirClave <> False And wsBaseDatos.Range("A" & contFila).Value <> ""
                             'fila,columna
        If (UCase(wsOrigen.Cells(4, "k")) = UCase(wsBaseDatos.Cells(contFila, "A"))) And escribirClave <> False Then
            escribirClave = False
    
        Else: contFila = contFila + 1
              
        End If
        
    Loop
    
    'Escribe el valor en Base de datos si no existe
    
    If escribirClave = True Then
       
        On Error GoTo 4
            'Clave
            wsBaseDatos.Cells(contFila, "A") = wsOrigen.Cells(4, "K")
            'Suaje
            wsBaseDatos.Cells(contFila, "B") = wsOrigen.Cells(2, "B")
            'Rep Paso
            wsBaseDatos.Cells(contFila, "C") = wsOrigen.Cells(5, "B")
            'Sist.Impresion 1
            wsBaseDatos.Cells(contFila, "D") = wsOrigen.Cells(6, "B")
            'Sist. Impresion 2
            wsBaseDatos.Cells(contFila, "E") = wsOrigen.Cells(7, "B")
            'Sist. Impresion 3
            wsBaseDatos.Cells(contFila, "F") = wsOrigen.Cells(8, "B")
            'Sist. Impresion 4
            wsBaseDatos.Cells(contFila, "G") = wsOrigen.Cells(9, "B")
            'Material 1
            wsBaseDatos.Cells(contFila, "H") = wsOrigen.Cells(11, "B")
            'Material 2
            wsBaseDatos.Cells(contFila, "I") = wsOrigen.Cells(12, "B")
            'Acabado 1
            wsBaseDatos.Cells(contFila, "J") = wsOrigen.Cells(13, "B")
            'Acabado 2
            wsBaseDatos.Cells(contFila, "K") = wsOrigen.Cells(14, "B")
            'Tintas y Maquina
            wsBaseDatos.Cells(contFila, "L") = wsOrigen.Cells(17, "B")
            'Descripcion
            wsBaseDatos.Cells(contFila, "M") = wsOrigen.Cells(15, "K")
            'FECHA
            wsBaseDatos.Cells(contFila, "N") = Now
                
        End If
        
        wsOrigen.Cells(8, "F") = ""
  End If
   
   Exit Sub
   
4: MsgBox "No se puede guardar Base de Datos, Archivo de solo LECTURA.", vbCritical, "¡ERROR!"

End Sub


'*******************************evento ACTIVA MODO DE CAPTURA*******************************
Private Sub cbActivarCap_Click()

 On Error GoTo 1   'Marca cualquier tipo de error al activar/abrir captura

    'Si fue activado, abre la captura
    If cbActivarCap.Value = True Then
        
        'CAPTURA
        libro = InputBox("¿En que archivo desea realizar la captura?", "Captura", "")
        Set wbDestino = Workbooks.Open("\\192.168.64.2\Usuarios\Eeo\Manufactura\Indicadores\Analisis de eficiencia\Analisis de Eficiencia\" & libro & ".xlsx")
        
        hoja = InputBox("¿En que hoja desea realizar la captura?", "Captura", "")
        Set wsDestino = wbDestino.Worksheets(hoja)
        
        'BASE DE DATOS
        Set wbBaseDatos = Workbooks.Open("\\192.168.64.2\Usuarios\Eeo\Manufactura\Indicadores\Analisis de eficiencia\Analisis de Eficiencia\Esp. de Claves.xlsm")
        Set wsBaseDatos = wbBaseDatos.Worksheets("BASE DE DATOS")
       
        '****REVISAR QUE NO ESTE EN SOLO LECTURA
        If wbDestino.ReadOnly Or wbBaseDatos.ReadOnly Then
            MsgBox "¡ERROR DE ESCRITURA!" & vbCrLf & vbCrLf & "El archivo está abierto por otro Usuario o se abrió en sólo lectura." & vbCrLf & vbCrLf & "¡No se GUARDARÁN los cambios!", vbCritical
            wbDestino.Close
            wbBaseDatos.Close
            cbActivarCap.Value = False
            Exit Sub
         End If
         
        capturar = True
        bCaptura.Enabled = True
        cbActivarCap.Caption = "Desactivar Modo Captura"
    
    'Si fue desactivado, guarda y cierra la captura
    ElseIf cbActivarCap.Value = False Then
        wbDestino.Save
        wbBaseDatos.Save
        wbDestino.Close
        wbBaseDatos.Close
        
        capturar = False
        bCaptura.Enabled = False
        cbActivarCap.Caption = "Activar Modo Captura"
    End If
    
    ThisWorkbook.Activate
    
    Exit Sub
    
1: If Err.Number Then Call Error(1)
                              
End Sub

'*******************************evento ACTIVA DOMINO*******************************


Private Sub cbDomino_Click()
    
    If cbDomino.Value = True And Range("K4").Value <> "" And Range("I11").Value <> 0 Then
    
        claveDom = Range("K4").Value
        contadorDom = 39
        gr_m2 = 0
        medidaDom = 0
        consumoDom = 0
        tintaDom = 0
        flushDom = 0
            
        'Buscar gr/m2
        Do While (contadorDom < 49)
    
            medidaDom = Range("G" & contadorDom).Value
          
            If (claveDom Like "*" & medidaDom & "*") Then
                gr_m2 = Range("H" & contadorDom).Value
                Exit Do
            End If
            
            contadorDom = contadorDom + 1
        Loop
        
        'Si no se encontro la medida reiniciamos el check
        If (gr_m2 = 0) Then
            cbDomino.Value = False
        
        Else
        
            'Sacar consumo con los m2
            consumoDom = gr_m2 * Range("I11").Value
            
            ' $TINTA
            tintaDom = consumoDom * Range("I40").Value
            
            ' $FLUSH
            flushDom = consumoDom * Range("J40").Value
            
            'Costo total
            Range("H26").Value = tintaDom + flushDom
            
        End If
        
    Else
        Range("H26").Value = 0
        cbDomino.Value = False
    End If
End Sub

'*******************************evento ACTIVA BOTON DE AREA POR MILLAR*******************************
Private Sub bArea_Click()
    
    On Error GoTo break
    
        If Range("B3:B4").HasFormula = False And Not IsEmpty(Range("B5")) And Not IsEmpty(Range("F3")) And Not IsEmpty(Range("B4")) Then
            
            ' Largo
            largo = Range("B4").Value
            ' anchoMat
            anchoMat = Range("F3").Value
            ' repeticiones
            rep = Range("B5").Value
            
            If Range("B6").Value <> "Flexografia (Top Seal)" Then
            
                ' AREA POR MILLAR con gap
                Range("B20").Value = ((largo + 3) / rep) * (anchoMat / 1000)
            Else
                'AREA POR MILLAR sin gap
                Range("B20").Value = (largo / rep) * (anchoMat / 1000)
            End If
        
        Else: MsgBox "ERROR: ¡Faltan datos!" & vbCrLf & vbCrLf & "Asegúrese de remplazar el largo, ancho en mms, rep. al paso y ancho del material para continuar.", vbQuestion
        
        End If
       
       Exit Sub
        
break: MsgBox ("ERROR: ¡Datos incorrectos!" & vbCrLf & vbCrLf & "No es posible calcular el Area.")
       Exit Sub

End Sub


'*******************************FUNCION Error: Gestiona los Posibles Errores en Ejecucion*******************************
Sub Error(numero As Integer)

If numero = 1 Then

   MsgBox "Se ha producido un error. Error = " & Err.Number & "  Error al abrir archivo, no se pudo activar el Modo Captura.", vbCritical
   
   bCaptura.Enabled = False
   cbActivarCap.Caption = "Activar Modo Captura"
   cbActivarCap.Value = False
   Exit Sub
   
ElseIf numero = 2 Then

    MsgBox "Se ha producido un error. Error = " & Err.Number & "  No se capturo el costeo, Se perdio el enlace con archivo.", vbCritical
    
    bCaptura.Enabled = False
    cbActivarCap.Caption = "Activar Modo Captura"
    cbActivarCap.Value = False
    capturar = False
    Exit Sub
    
ElseIf numero = 3 Then

    MsgBox "Se ha producido un error. Error = " & Err.Number & "  Error al buscar Margen y Comisión o al intentar capturar en modo lectura.", vbCritical
    
    bCaptura.Enabled = False
    cbActivarCap.Caption = "Activar Modo Captura"
    cbActivarCap.Value = False
    Exit Sub
        
End If

Exit Sub

End Sub

'*******************************FUNCION limpiar: Al capturar el costeo limpia todas las celdas*******************************

Private Sub limpiar()

    'Regresar contador archivo interno a 1
    wsOrigen.Cells(3, "l") = 1
    
    'LIMPIAR TIEMPOS MUERTOS
        
    wsOrigen.Cells(26, "J") = ""
    wsOrigen.Cells(27, "J") = ""
    wsOrigen.Cells(28, "J") = ""
    wsOrigen.Cells(29, "J") = ""
    wsOrigen.Cells(30, "J") = ""
    wsOrigen.Cells(31, "J") = ""
    wsOrigen.Cells(26, "L") = ""
    wsOrigen.Cells(27, "L") = ""
    wsOrigen.Cells(28, "L") = ""
    wsOrigen.Cells(29, "L") = ""
    wsOrigen.Cells(30, "L") = ""
    wsOrigen.Cells(31, "L") = ""
    
    'LIMPIAR LAS DEMAS CELDAS
    
    wsOrigen.Cells(2, "B") = ""
    wsOrigen.Cells(5, "B") = ""
    wsOrigen.Cells(3, "F") = ""
    wsOrigen.Cells(7, "B") = ""
    wsOrigen.Cells(8, "B") = ""
    wsOrigen.Cells(9, "B") = ""
    wsOrigen.Cells(11, "B") = ""
    wsOrigen.Cells(12, "B") = ""
    wsOrigen.Cells(13, "B") = ""
    wsOrigen.Cells(14, "B") = ""
    wsOrigen.Cells(16, "B") = ""
    wsOrigen.Cells(17, "B") = ""
    wsOrigen.Cells(18, "B") = ""
    
    wsOrigen.Cells(11, "H") = ""
    wsOrigen.Cells(12, "H") = ""
    wsOrigen.Cells(13, "H") = ""
    wsOrigen.Cells(15, "H") = ""
    wsOrigen.Cells(17, "H") = ""
    
    wsOrigen.Cells(3, "K") = ""
    wsOrigen.Cells(4, "K") = ""
    wsOrigen.Cells(5, "K") = ""
    
    wsOrigen.Cells(8, "K") = ""
    wsOrigen.Cells(9, "K") = ""
    wsOrigen.Cells(10, "K") = ""
    wsOrigen.Cells(8, "L") = ""
    wsOrigen.Cells(9, "L") = ""
    wsOrigen.Cells(10, "L") = ""
    wsOrigen.Cells(8, "M") = ""
    wsOrigen.Cells(9, "M") = ""
    wsOrigen.Cells(10, "M") = ""
    
    wsOrigen.Cells(13, "K") = ""
    wsOrigen.Cells(15, "K") = ""
    wsOrigen.Cells(17, "K") = ""
    wsOrigen.Cells(20, "K") = ""
    wsOrigen.Cells(22, "K") = ""
    wsOrigen.Cells(10, "K") = ""
    
    
    'REINICIAR DOMINO
    Range("H26").Value = 0
    cbDomino.Value = False
    
    'REINICIAR FORMULAS DE AREA POR MILLAR SOLAMENTE SI SE BORRÓ LA FORMULA DE AxM
     If Range("B20").HasFormula = False Then
        'Ancho
        Range("B3").Formula = Range("W5").Formula
        'Largo
        Range("B4").Formula = Range("W6").Formula
        'Area
        Range("B20").Formula = Range("W7").Formula
        'Repeticiones
        Range("B5").Value = ""
        'Suaje
        Range("B2").Value = ""
     End If
     
End Sub

'*******************************FUNCION Worksheet_Change:Funcion CARGAR registros desde base Datos*******************************

Private Sub Worksheet_Change(ByVal target As Range)
 
     If target.Row = 8 And target.Column = 6 And Range("f8") <> "" Then
   
        contFila2 = 2
        encontrarClave = False
        Range("k4") = Range("f8")
        
 On Error GoTo 5
 
        'buscar
        Do While encontrarClave <> True And wsBaseDatos.Range("A" & contFila2).Value <> "" And Range("f8").Value <> ""
                                               'fila,columna
            If (UCase(Range("f8")) = UCase(wsBaseDatos.Cells(contFila2, "A"))) And encontrarClave = False Then
                encontrarClave = True

            Else: contFila2 = contFila2 + 1
                  
            End If
        Loop
        
        'cargar datos
        If encontrarClave = True Then
        
            'Suaje
             Range("B2") = wsBaseDatos.Cells(contFila2, "B")
            'Rep Paso
             Range("B5") = wsBaseDatos.Cells(contFila2, "C")
             'Sist. Impresion 1
             Range("B6") = wsBaseDatos.Cells(contFila2, "D")
            'Sist. Impresion 2
             Range("B7") = wsBaseDatos.Cells(contFila2, "E")
            'Sist. Impresion 3
             Range("B8") = wsBaseDatos.Cells(contFila2, "F")
            'Sist. Impresion 4
             Range("B9") = wsBaseDatos.Cells(contFila2, "G")
            'Material 1
             Range("B11") = wsBaseDatos.Cells(contFila2, "H")
            'Material 2
             Range("B12") = wsBaseDatos.Cells(contFila2, "I")
            'Acabado 1
             Range("B13") = wsBaseDatos.Cells(contFila2, "J")
            'Acabado 2
             Range("B14") = wsBaseDatos.Cells(contFila2, "K")
            'Tintas y Maquina
             Range("B17") = wsBaseDatos.Cells(contFila2, "L")
            'Descripcion
             Range("K15") = wsBaseDatos.Cells(contFila2, "M")
        
        End If
        
        Range("f8") = ""
    
    End If
    
    Exit Sub
    
5: MsgBox "¡Active/Reinicie modo captura para cargar datos!", vbExclamation
   Range("f8").Value = ""
   
End Sub
















