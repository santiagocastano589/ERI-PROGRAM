'##############################################################################
'  GENERADOR FEV-RIPS POR FACTURA, SEDE Y MODALIDAD
'  Resolución 2275 de 2023 - estructura de la plantilla Minsalud v1 (0948)
'
'  *** VERSIÓN LIBREOFFICE CALC *** (Windows, Linux o Mac)
'  Usa la compatibilidad VBA de LibreOffice (Option VBASupport 1) y, para
'  guardar .xlsx y JSON UTF-8, las funciones propias de LibreOffice (UNO).
'
'  USO
'    1. Hojas de configuración (todas editables sin tocar el código):
'       CONFIG       datos fijos de la IPS y opciones generales
'       SEDES        Unidad Funcional -> Sede -> nombre corto de pestaña
'       MODALIDADES  por empresa/contrato: CAPITA o EVENTO y régimen
'       CAMPOS_EXTRA campos adicionales (copiar, cruzar con tablas, fijos)
'       TABLAS       tablas para los cruces (hojas de este libro o archivos)
'       COLUMNAS     columnas de CONSOLIDADO, AUDITORIA y Excel por FACTURA
'       MEDICOS, NT_FOMAG, SIESA_FOMAG  tablas de referencia
'    2. Botón "PROCESAR ARCHIVO" y elegir el informe (.xls/.xlsx/.ods/.csv;
'       también el .xls que en realidad es HTML).
'
'  RESULTADO (carpeta SALIDA_FEV_RIPS_aaaammdd_hhmmss junto al informe):
'    CONSOLIDADO_<desde>_AL_<hasta>.xlsx              una hoja por sede
'    AUDITORIA_<desde>_AL_<hasta>.xlsx                una hoja por sede
'    [<EMPRESA>\]<FACTURA>\<FACTURA>.xlsx              una hoja por sede
'    [<EMPRESA>\]<FACTURA>\CAPITA\RIPS_<FACTURA>.json  cápita: 1 archivo
'    [<EMPRESA>\]<FACTURA>\EVENTO\<REGIMEN>\<TIPO><DOC>_<FACTURA>.json
'         REGIMEN = CONTRIBUTIVO, SUBSIDIADO, ESPECIAL o SIN_REGIMEN
'    LOG_PROCESO.txt                                  resumen y avisos
'
'  SECCIONES DEL CÓDIGO (busque el texto  >>> MAPEO ):
'    >>> MAPEO 0  Campos calculados (SEDE, PACIENTE, FACTURA, MODALIDAD...)
'    >>> MAPEO 1  Archivos Excel según la hoja COLUMNAS
'    >>> MAPEO 2  Usuario (JSON)
'    >>> MAPEO 3  Medicamentos (JSON)
'    >>> MAPEO 4  Otros servicios (JSON)
'    >>> MAPEO 5  Encabezado de la factura (JSON)
'    >>> MAPEO 6  Reglas: factura, régimen, sede, tipo de servicio
'    >>> MAPEO 6b Modalidad y régimen por empresa (hoja MODALIDADES)
'
'  Los campos extra (CAMPOS_EXTRA) también alimentan el JSON: si crea un campo
'  llamado CEDULA MEDICO, CODIGODXI, UNIDAD MIN DISPENSACION, DIAS TRATAMIENTO,
'  NUM AUTORIZACION, CONCENTRACION, UNIDAD MEDIDA, FORMA FARMACEUTICA o TIPO OS,
'  se usa en el FEV-RIPS en lugar del valor por defecto.
'##############################################################################
Option VBASupport 1
Option Explicit

Private Const HOJA_CONFIG As String = "CONFIG"
Private Const HOJA_SEDES As String = "SEDES"
Private Const HOJA_LOG As String = "LOG"
Private Const HOJA_INICIO As String = "INICIO"
Private Const SEP_LOG As String = "~|~"
Private Const HOJA_CAMPOS As String = "CAMPOS_EXTRA"
Private Const HOJA_TABLAS As String = "TABLAS"
Private Const HOJA_COLUMNAS As String = "COLUMNAS"
Private Const HOJA_MODALIDADES As String = "MODALIDADES"

' ---- Estado del proceso ------------------------------------------------------
Private mDatos As Variant          ' matriz con los datos de entrada
Private mFilaEnc As Long           ' fila del encabezado dentro de mDatos
Private mUltFila As Long           ' última fila de datos
Private mOffsetFila As Long        ' para reportar la fila real del Excel
Private mCols As Collection        ' encabezado normalizado -> índice columna
Private mSedes As Collection       ' unidad funcional normalizada -> sede
Private mHojas As Collection       ' sede normalizada -> nombre corto de pestaña
Private mCfg As Collection         ' clave CONFIG -> valor
Private mLog As Collection         ' mensajes del proceso
Private mLogUnico As Collection    ' evita repetir mensajes iguales
Private mSilencioso As Boolean
Private mSep As String
Private mDocTmp As Object          ' libro en construcción (para cerrarlo si hay error)
Private mFmtFecha As String
Private mTodas As Collection       ' todas las filas válidas (para consolidado/auditoría)

' ---- Campos extra (enriquecimiento) ---------------------------------------
Private mExtraNom As Collection    ' nombre normalizado -> índice
Private mExtraTit() As String      ' nombre visible del campo
Private mExtraN As Long
Private mExtra() As Variant        ' valores calculados (fila, campo)
Private mRegN As Long              ' reglas de CAMPOS_EXTRA
Private mRegCampo() As Long, mRegTipo() As String, mRegOrigen() As String
Private mRegTabla() As String, mRegLlaveTab() As String, mRegColTab() As String
Private mRegSobre() As Boolean, mRegLlenas() As Long
Private mRegIdx() As Object        ' índice del cruce: llave -> valor
Private mTabTmp As Variant         ' tabla en carga
Private mTabEnc As Long
Private mTabNombre As String

' ---- Columnas de salida y modalidades -----------------------------------
Private mSalN As Long
Private mSalArch() As String, mSalTit() As String, mSalCampo() As String, mSalFmt() As String
Private mModN As Long
Private mModEmp() As String, mModTxt() As String, mModMod() As String, mModReg() As String
Private mFilaRegla() As Long       ' regla de MODALIDADES por fila (-1 = sin calcular)

' ---- Contadores ------------------------------------------------------------
Private nCarpetas As Long, nExcel As Long
Private nJsonCapita As Long, nJsonContrib As Long, nJsonSubs As Long, nJsonSinReg As Long
Private nJsonEsp As Long, nConsol As Long, nAudit As Long
Private nFilasOk As Long, nFilasOmit As Long, nAdv As Long, nErr As Long

'==============================================================================
'  PUNTOS DE ENTRADA
'==============================================================================

' Botón principal: pide el archivo y procesa.
Public Sub ProcesarFevRips()
    Dim fp As Object, ruta As String
    Set fp = CreateUnoService("com.sun.star.ui.dialogs.FilePicker")
    fp.setTitle("Seleccione el archivo de facturación")
    fp.appendFilter("Hojas de cálculo (*.xlsx, *.xls, *.xlsm, *.ods, *.csv)", "*.xlsx;*.xls;*.xlsm;*.ods;*.csv")
    fp.appendFilter("Todos los archivos (*.*)", "*.*")
    If fp.execute() <> 1 Then Exit Sub      ' canceló
    ruta = ConvertFromURL(fp.getFiles()(0))
    mSilencioso = False
    EjecutarProceso ruta, ""
End Sub

' Para automatizar sin ventanas (ruta de entrada y carpeta de salida fijas).
Public Sub ProcesarArchivoSilencioso(ByVal rutaEntrada As String, ByVal carpetaSalida As String)
    mSilencioso = True
    EjecutarProceso rutaEntrada, carpetaSalida
End Sub

' Crea (si faltan) las hojas CONFIG, SEDES, LOG y el botón en INICIO.
Public Sub Configurar()
    CrearHojaConfig
    CrearHojaSedes
    ObtenerHoja HOJA_LOG
    ObtenerHoja HOJA_MODALIDADES
    ObtenerHoja HOJA_CAMPOS
    ObtenerHoja HOJA_TABLAS
    ObtenerHoja HOJA_COLUMNAS
End Sub

'==============================================================================
'  PROCESO PRINCIPAL
'==============================================================================
Private Sub EjecutarProceso(ByVal rutaEntrada As String, ByVal salidaForzada As String)
    Dim t0 As Double, raiz As String, i As Long
    Dim facturas As Collection, nombres As Collection

    t0 = Timer
    ReiniciarEstado
    Configurar
    CargarConfig
    mSep = SeparadorRuta()
    mFmtFecha = UCase(Cfg("FORMATO_FECHA_ENTRADA", "MDY"))

    If Not LeerEntrada(rutaEntrada) Then GoTo Fin
    If Not ValidarColumnas() Then GoTo Fin
    CargarSedes
    CargarModalidades
    CargarColumnasSalida
    CargarCamposExtra
    ReDim mFilaRegla(1 To mUltFila)
    For i = 1 To mUltFila: mFilaRegla(i) = -1: Next i

    ' Carpeta raíz de salida
    raiz = salidaForzada
    If raiz = "" Then raiz = Cfg("CARPETA_SALIDA", "")
    If raiz = "" Then raiz = CarpetaDe(rutaEntrada) & mSep & "SALIDA_FEV_RIPS_" & Format(Now, "yyyymmdd") & "_" & Format(Now, "hhmmss")
    If Right(raiz, 1) = mSep Then raiz = Left(raiz, Len(raiz) - 1)
    If Not CrearCarpeta(raiz) Then
        Registrar "ERROR", "", 0, "No se pudo crear la carpeta de salida: " & raiz
        GoTo Fin
    End If

    ' Campos adicionales: tablas de cruce y reglas de CAMPOS_EXTRA
    PrepararCruces
    Enriquecer

    AgruparFacturas facturas, nombres
    If nombres.Count = 0 Then
        Registrar "ERROR", "", 0, "No se encontraron filas válidas para procesar."
        GoTo Fin
    End If

    On Error Resume Next
    ThisComponent.lockControllers
    On Error GoTo 0
    For i = 1 To nombres.Count
        ProcesarFactura CStr(nombres.Item(i)), facturas.Item(i), raiz
    Next i

    ' Consolidado y archivo para auditores (todas las facturas, una hoja por sede)
    GenerarArchivosGlobales raiz

Fin:
    On Error Resume Next
    If ThisComponent.hasControllersLocked Then ThisComponent.unlockControllers
    EscribirLog raiz, rutaEntrada, Timer - t0
    MostrarResumen raiz, Timer - t0
End Sub

Private Sub ReiniciarEstado()
    Set mCols = New Collection
    Set mSedes = New Collection
    Set mHojas = New Collection
    Set mCfg = New Collection
    Set mLog = New Collection
    Set mLogUnico = New Collection
    mDatos = Empty
    mFilaEnc = 0: mUltFila = 0: mOffsetFila = 0
    nCarpetas = 0: nExcel = 0
    nJsonCapita = 0: nJsonContrib = 0: nJsonSubs = 0: nJsonSinReg = 0
    nFilasOk = 0: nFilasOmit = 0: nAdv = 0: nErr = 0
    nJsonEsp = 0: nConsol = 0: nAudit = 0
    mExtraN = 0: mRegN = 0: mSalN = 0: mModN = 0
    Set mExtraNom = New Collection
    Set mTodas = New Collection
    mTabTmp = Empty
End Sub

'------------------------------------------------------------------------------
'  Procesa una factura: carpeta + Excel por sede + JSON según modalidad
'------------------------------------------------------------------------------
Private Sub ProcesarFactura(ByVal fac As String, ByVal filas As Collection, ByVal raiz As String)
    Dim carpeta As String, modalidad As String, nombreFac As String
    Dim pacientes As Collection, etiq As Collection, p As Long
    Dim regimen As String, subCarpeta As String, archivo As String, r As Long
    Dim filasCap As Collection, filasEv As Collection, f As Variant

    On Error GoTo ErrFactura
    nombreFac = NombreSeguro(fac)
    If nombreFac <> fac Then
        Registrar "AVISO", fac, 0, "El número de factura tiene caracteres no válidos para carpeta; se usó '" & nombreFac & "'."
    End If
    carpeta = raiz
    If SiCfg("CARPETA_POR_EMPRESA") Then carpeta = carpeta & mSep & NombreSeguro(Txt(filas.Item(1), "empresa"))
    carpeta = carpeta & mSep & nombreFac
    CrearCarpeta carpeta
    nCarpetas = nCarpetas + 1

    ' A) Excel de la factura, una hoja por sede (columnas: hoja COLUMNAS, FACTURA)
    If SiCfg("GENERAR_EXCEL_FACTURA") Then
        If GenerarLibroPorSede(carpeta & mSep & nombreFac & ".xlsx", "FACTURA", filas) Then nExcel = nExcel + 1
    End If

    ' B) JSON FEV-RIPS: las filas de cápita y de evento se separan (MODALIDADES)
    Set filasCap = New Collection
    Set filasEv = New Collection
    For Each f In filas
        If EsCapitaFila(CLng(f)) Then
            filasCap.Add CLng(f)
        Else
            filasEv.Add CLng(f)
        End If
    Next f
    If filasCap.Count > 0 And filasEv.Count > 0 Then
        Registrar "AVISO", fac, 0, "La factura tiene filas de cápita (" & filasCap.Count & ") y de evento (" & filasEv.Count & _
                  "); se generan el JSON de cápita y los de evento por separado."
    End If
    If filasCap.Count > 0 Then
        CrearCarpeta carpeta & mSep & "CAPITA"
        archivo = carpeta & mSep & "CAPITA" & mSep & "RIPS_" & nombreFac & ".json"
        GuardarTexto archivo, JsonFactura(fac, filasCap)
        nJsonCapita = nJsonCapita + 1
    End If
    If filasEv.Count > 0 Then
        Set pacientes = Agrupar(filasEv, "PACIENTE", etiq)
        CrearCarpeta carpeta & mSep & "EVENTO"
        For p = 1 To pacientes.Count
            r = pacientes.Item(p).Item(1)
            regimen = RegimenFila(r, fac)
            subCarpeta = carpeta & mSep & "EVENTO" & mSep & regimen
            CrearCarpeta subCarpeta
            archivo = subCarpeta & mSep & NombreSeguro(UCase(Txt(r, "tipodocumento")) & Txt(r, "nrodocumento") & "_" & nombreFac) & ".json"
            GuardarTexto archivo, JsonFactura(fac, pacientes.Item(p))
            Select Case regimen
                Case "CONTRIBUTIVO": nJsonContrib = nJsonContrib + 1
                Case "SUBSIDIADO": nJsonSubs = nJsonSubs + 1
                Case "ESPECIAL": nJsonEsp = nJsonEsp + 1
                Case Else: nJsonSinReg = nJsonSinReg + 1
            End Select
        Next p
    End If
    Exit Sub

ErrFactura:
    nErr = nErr + 1
    Registrar "ERROR", fac, 0, "Error procesando la factura: " & Err.Description
    On Error Resume Next
    If Not mDocTmp Is Nothing Then mDocTmp.close(True)
    Set mDocTmp = Nothing
End Sub

'==============================================================================
'  LECTURA Y VALIDACIÓN DE LA ENTRADA
'==============================================================================
Private Function LeerEntrada(ByVal ruta As String) As Boolean
    Dim wbIn As Object, ws As Object, nomHoja As String, cur As Object, arr As Variant
    Dim r As Long, c As Long, k As String, maxR As Long, ultR As Long, ultC As Long, v As Variant

    ' Abre el archivo oculto y copia la zona usada a mDatos(1..n, 1..m)
    On Error GoTo ErrAbrir
    Set wbIn = AbrirOculto(ruta)
    nomHoja = Cfg("HOJA_ENTRADA", "")
    If nomHoja <> "" Then
        Set ws = wbIn.getSheets().getByName(nomHoja)
    Else
        Set ws = wbIn.getSheets().getByIndex(0)
    End If
    Set cur = ws.createCursor()
    cur.gotoEndOfUsedArea(False)
    ultR = cur.getRangeAddress().EndRow
    ultC = cur.getRangeAddress().EndColumn
    arr = ws.getCellRangeByPosition(0, 0, ultC, ultR).getDataArray()
    ReDim mDatos(1 To ultR + 1, 1 To ultC + 1)
    For r = 0 To ultR
        For c = 0 To ultC
            v = arr(r)(c)
            If VarType(v) = vbString Then
                If v = "" Then v = Empty
            End If
            mDatos(r + 1, c + 1) = v
        Next c
    Next r
    mOffsetFila = 0
    wbIn.close(True)
    Set wbIn = Nothing
    On Error GoTo 0

    If Not IsArray(mDatos) Then
        Registrar "ERROR", "", 0, "El archivo de entrada está vacío."
        Exit Function
    End If
    mUltFila = UBound(mDatos, 1)

    ' Buscar la fila de encabezados (primeras 20 filas)
    maxR = mUltFila: If maxR > 20 Then maxR = 20
    For r = 1 To maxR
        For c = 1 To UBound(mDatos, 2)
            k = Norm(ValorATexto(mDatos(r, c)))
            If k = "numerofactura" Or k = "nrodocumento" Then mFilaEnc = r: Exit For
        Next c
        If mFilaEnc > 0 Then Exit For
    Next r
    If mFilaEnc = 0 Then
        Registrar "ERROR", "", 0, "No se encontró la fila de encabezados (debe contener 'Numero Factura' y 'Nro Documento')."
        Exit Function
    End If

    For c = 1 To UBound(mDatos, 2)
        k = Norm(ValorATexto(mDatos(mFilaEnc, c)))
        If k <> "" Then
            If ColIdx(k) = 0 Then
                mCols.Add c, k
            ElseIf ConDatos(c) > ConDatos(ColIdx(k)) Then
                ' Encabezado repetido (p. ej. "Numero Factura" vacía y "numero factura"
                ' agregada a mano): se usa la columna que sí tiene datos.
                RegistrarUnico "AVISO", "", 0, "La columna '" & ValorATexto(mDatos(mFilaEnc, c)) & _
                    "' está repetida; se usa la que tiene datos (columna " & LetraColumna(c) & ")."
                mCols.Remove k
                mCols.Add c, k
            End If
        End If
    Next c
    LeerEntrada = True
    Exit Function

ErrAbrir:
    Registrar "ERROR", "", 0, "No se pudo abrir/leer el archivo de entrada: " & Err.Description
    On Error Resume Next
    If Not wbIn Is Nothing Then wbIn.close(True)
End Function

Private Function ValidarColumnas() As Boolean
    Dim obligatorias As Variant, recomendadas As Variant, i As Long, faltan As String
    obligatorias = Array("tipodocumento", "nrodocumento", "numerofactura")
    recomendadas = Array("prefijofactura", "nroestudio", "contrato", "tipousuario", "primernombre", "primerapellido", _
                         "fechanacimiento", "sexo", "unidadfuncionalcargos", "codigoproccodigoarticulo", "cum", "cargo", _
                         "valorunitario", "cantidadservicio", "totalservicio", "fechaservicio", "fechaingreso", _
                         "horaing", "usuariocargo")
    For i = LBound(obligatorias) To UBound(obligatorias)
        If ColIdx(CStr(obligatorias(i))) = 0 Then faltan = faltan & " " & obligatorias(i)
    Next i
    If faltan <> "" Then
        Registrar "ERROR", "", 0, "Faltan columnas obligatorias:" & faltan & ". Proceso cancelado."
        Exit Function
    End If
    For i = LBound(recomendadas) To UBound(recomendadas)
        If ColIdx(CStr(recomendadas(i))) = 0 Then
            Registrar "AVISO", "", 0, "No existe la columna '" & recomendadas(i) & "'; los campos que dependen de ella quedarán vacíos."
        End If
    Next i
    ValidarColumnas = True
End Function

' Agrupa las filas por número de factura (conserva el orden de aparición).
Private Sub AgruparFacturas(ByRef facturas As Collection, ByRef nombres As Collection)
    Dim r As Long, fac As String, g As Collection, omitirVacias As Boolean, emp As String
    Set facturas = New Collection
    Set nombres = New Collection
    omitirVacias = (UCase(Cfg("FACTURA_VACIA", "SIN_FACTURA")) = "OMITIR")

    For r = mFilaEnc + 1 To mUltFila
        If FilaVacia(r) Then GoTo Siguiente
        If Txt(r, "nrodocumento") = "" Then
            Registrar "AVISO", "", r, "Fila sin número de documento del paciente; se omite."
            nFilasOmit = nFilasOmit + 1
            GoTo Siguiente
        End If
        fac = NumeroFactura(r)
        If fac = "" Then
            If omitirVacias Then
                Registrar "AVISO", "", r, "Fila sin número de factura; se omite (FACTURA_VACIA=OMITIR)."
                nFilasOmit = nFilasOmit + 1
                GoTo Siguiente
            End If
            ' Se separan por empresa para no mezclar entidades: SIN_FACTURA_<código>
            emp = Txt(r, "codigoempresa")
            If emp = "" Then emp = Txt(r, "empresa")
            fac = Cfg("FACTURA_VACIA", "SIN_FACTURA")
            If emp <> "" Then fac = fac & "_" & NombreSeguro(emp)
            RegistrarUnico "AVISO", fac, 0, "Hay filas sin número de factura de " & Txt(r, "empresa") & "; se agrupan en la carpeta '" & fac & "'."
        End If
        Set g = Nothing
        On Error Resume Next
        Set g = facturas.Item("F" & fac)
        On Error GoTo 0
        If g Is Nothing Then
            Set g = New Collection
            facturas.Add g, "F" & fac
            nombres.Add fac
        End If
        g.Add r
        mTodas.Add r
        nFilasOk = nFilasOk + 1
Siguiente:
    Next r
End Sub

' Agrupa filas por "PACIENTE" o "SEDE". Devuelve grupos y sus etiquetas.
Private Function Agrupar(ByVal filas As Collection, ByVal criterio As String, ByRef etiquetas As Collection) As Collection
    Dim grupos As Collection, f As Variant, k As String, g As Collection
    Set grupos = New Collection
    Set etiquetas = New Collection
    For Each f In filas
        If criterio = "SEDE" Then
            k = SedeFila(CLng(f))
        Else
            k = UCase(Txt(CLng(f), "tipodocumento")) & "|" & Txt(CLng(f), "nrodocumento")
        End If
        Set g = Nothing
        On Error Resume Next
        Set g = grupos.Item("K" & k)
        On Error GoTo 0
        If g Is Nothing Then
            Set g = New Collection
            grupos.Add g, "K" & k
            etiquetas.Add k
        End If
        g.Add CLng(f)
    Next f
    Set Agrupar = grupos
End Function

'==============================================================================
'  >>> MAPEO 6  REGLAS DE NEGOCIO (modalidad, régimen, sede, tipo de servicio)
'==============================================================================

' Número de factura = Prefijo + Número. Vacío o 0 = sin factura.
Private Function NumeroFactura(ByVal r As Long) As String
    Dim pref As String, num As String
    pref = Txt(r, "prefijofactura")
    num = Txt(r, "numerofactura")
    If num = "" Or num = "0" Then Exit Function
    If pref <> "" And UCase(Left(num, Len(pref))) <> UCase(pref) Then num = pref & num
    NumeroFactura = num
End Function

' CÁPITA / EVENTO: primero la hoja MODALIDADES (por empresa y contrato); si
' ninguna fila coincide, CÁPITA cuando el contrato contiene PALABRAS_CAPITA.
Private Function EsCapitaFila(ByVal r As Long) As Boolean
    Dim palabras() As String, i As Long, contrato As String, k As Long
    k = ReglaFila(r)
    If k > 0 Then EsCapitaFila = (mModMod(k) = "CAPITA"): Exit Function
    RegistrarUnico "AVISO", "", 0, "Contrato sin regla en MODALIDADES (se usa PALABRAS_CAPITA): " & Txt(r, "empresa") & " / " & Txt(r, "contrato")
    contrato = Norm(Txt(r, "contrato") & " " & Txt(r, "modalidad"))
    palabras = Split(Cfg("PALABRAS_CAPITA", "CAPITA"), ",")
    For i = LBound(palabras) To UBound(palabras)
        If Norm(palabras(i)) <> "" Then
            If InStr(contrato, Norm(palabras(i))) > 0 Then EsCapitaFila = True: Exit Function
        End If
    Next i
End Function


' Régimen: el de la hoja MODALIDADES si la regla lo define; si no, por
' tipoUsuario según las listas de CONFIG.
Private Function RegimenFila(ByVal r As Long, ByVal fac As String) As String
    Dim t As String, k As Long
    k = ReglaFila(r)
    If k > 0 Then
        If mModReg(k) <> "" Then RegimenFila = mModReg(k): Exit Function
    End If
    t = TipoUsuario(r)
    If EnLista(t, Cfg("TIPOS_CONTRIBUTIVO", "01,02,03")) Then
        RegimenFila = "CONTRIBUTIVO"
    ElseIf EnLista(t, Cfg("TIPOS_SUBSIDIADO", "04")) Then
        RegimenFila = "SUBSIDIADO"
    ElseIf EnLista(t, Cfg("TIPOS_ESPECIAL", "06,07")) Then
        RegimenFila = "ESPECIAL"
    Else
        RegimenFila = "SIN_REGIMEN"
        RegistrarUnico "AVISO", fac, r, "Paciente " & Txt(r, "tipodocumento") & " " & Txt(r, "nrodocumento") & _
                  " con tipoUsuario '" & t & "' sin régimen claro; se guarda en SIN_REGIMEN."
    End If
End Function

' Sede: columna "Sede" si existe; si no, tabla SEDES por Unidad Funcional.
Private Function SedeFila(ByVal r As Long) As String
    Dim uf As String, s As String
    s = Txt(r, "sede")
    If s <> "" Then SedeFila = s: Exit Function
    uf = Txt(r, "unidadfuncionalcargos")
    If uf = "" Then uf = Txt(r, "unidadfuncionalingreso")
    If uf = "" Then
        SedeFila = "SIN SEDE"
        Registrar "AVISO", NumeroFactura(r), r, "Fila sin Unidad Funcional; se asigna a 'SIN SEDE'."
        Exit Function
    End If
    On Error Resume Next
    s = mSedes.Item(Norm(uf))
    On Error GoTo 0
    If s = "" Then
        s = uf
        RegistrarUnico "AVISO", "", 0, "Unidad funcional '" & uf & "' no está en la hoja SEDES; se usa el mismo nombre como sede."
    End If
    SedeFila = s
End Function

' Nombre de pestaña: columna NOMBRE HOJA de SEDES; si está vacía, la sede.
Private Function NombrePestana(ByVal sede As String) As String
    Dim h As String
    On Error Resume Next
    h = mHojas.Item(Norm(sede))
    On Error GoTo 0
    If h = "" Then h = sede
    NombrePestana = h
End Function

' Con CUM va a "medicamentos" (configurable); sin CUM va a "otrosServicios".
Private Function EsMedicamento(ByVal r As Long) As Boolean
    If Txt(r, "cum") = "" Then Exit Function
    EsMedicamento = (LCase(Cfg("MEDICAMENTOS_CON_CUM_EN", "medicamentos")) = "medicamentos")
End Function

' Clave de formato numérico (la crea si no existe).
Private Function ClaveFormato(ByVal doc As Object, ByVal codigo As String) As Long
    Dim fmts As Object, loc As Object, k As Long
    loc = CreateUnoStruct("com.sun.star.lang.Locale")
    loc.Language = "en": loc.Country = "US"
    Set fmts = doc.getNumberFormats()
    k = fmts.queryKey(codigo, loc, False)
    If k = -1 Then k = fmts.addNew(codigo, loc)
    ClaveFormato = k
End Function

Private Function PV(ByVal nombre As String, ByVal valor As Variant) As Object
    Dim p As Object
    p = CreateUnoStruct("com.sun.star.beans.PropertyValue")
    p.Name = nombre
    p.Value = valor
    PV = p
End Function

Private Function SeparadorRuta() As String
    If GetGUIType() = 1 Then SeparadorRuta = "\" Else SeparadorRuta = "/"
End Function

'==============================================================================
'  >>> MAPEO 0  CAMPOS CALCULADOS (disponibles en COLUMNAS y CAMPOS_EXTRA)
'  Nombre a usar en la hoja (sin importar tildes/espacios)  ->  cálculo.
'  Cualquier otro nombre se busca primero en los CAMPOS_EXTRA y luego como
'  encabezado del informe (p. ej. "Nro Estudio", "Cargo", "Empresa").
'  Para agregar un campo calculado nuevo: agregue un "Case" aquí.
'==============================================================================
Private Function Campo(ByVal r As Long, ByVal clave As String) As Variant
    Dim f As Variant, t As String
    Select Case clave
        Case "", "vacio"
            Campo = ""
        Case "sede"
            Campo = SedeFila(r)
        Case "paciente", "nombrecompleto"
            Campo = NombrePaciente(r)
        Case "idpaciente"
            Campo = UCase(Txt(r, "tipodocumento")) & " - " & Txt(r, "nrodocumento")
        Case "fechadispensacion"
            f = FechaServicioFila(r)
            If IsEmpty(f) Then Campo = "" Else Campo = CDate(Int(CDbl(f)))
        Case "horadispensacion"
            t = FechaHoraServicio(r)
            If t <> "" Then Campo = Right(t, 5) Else Campo = ""
        Case "fechahoradispensacion"
            Campo = FechaHoraServicio(r)
        Case "fechares0948"
            Campo = FechaHoraIngreso(r)
        Case "fechanacimiento"
            Campo = FmtF(AFecha(Valor(r, "fechanacimiento")))
        Case "factura"
            Campo = NumeroFactura(r)
            If Campo = "" Then Campo = Cfg("FACTURA_VACIA", "SIN_FACTURA")
        Case "modalidad"
            If EsCapitaFila(r) Then Campo = "CAPITA" Else Campo = "EVENTO"
        Case "regimen"
            Campo = RegimenFila(r, NumeroFactura(r))
        Case "tipousuario"
            Campo = TipoUsuario(r)
        Case "cedulamedico"
            Campo = DocProfesional(r)
        Case "diagnostico"
            Campo = Diagnostico(r)
        Case "cantidadordenada"
            Campo = TxtAlt(r, "cantidadordenada|cantidadservicio")
        Case "valortotal"
            Campo = ValorTotal(r)
        Case "unidadmindispensacion"
            Campo = TxtOCfg(r, "unidadmindispensacion|unidadmindispensa|unidadminimadispensacion", "UNIDAD_MIN_DISPENSA_DEFECTO")
        Case Else
            Campo = Txt(r, clave)
    End Select
End Function

Private Function CampoTxt(ByVal r As Long, ByVal clave As String) As String
    CampoTxt = ValorATexto(Campo(r, clave))
End Function

Private Function FechaServicioFila(ByVal r As Long) As Variant
    FechaServicioFila = AFecha(Valor(r, "fechaservicio"))
    If IsEmpty(FechaServicioFila) Then FechaServicioFila = AFecha(Valor(r, "fechaingreso"))
End Function

'==============================================================================
'  CAMPOS EXTRA (enriquecimiento): hojas CAMPOS_EXTRA y TABLAS
'  Tipos de regla:
'    CAMPO  ORIGEN = campo(s) a copiar, alternativas separadas por |
'    FIJO   ORIGEN = valor fijo
'    CRUCE  ORIGEN = campo(s) llave en los datos, unidos con +
'           TABLA  = nombre de la tabla (hoja TABLAS)
'           LLAVE EN TABLA = columna(s) llave de la tabla, unidas con +
'           COLUMNA A TRAER = columna de la tabla con el valor
'  Las reglas se aplican en orden. Si el campo ya tiene valor (en el informe
'  o por una regla anterior) no se cambia, salvo SOBRESCRIBIR = SI.
'==============================================================================
Private Sub CargarCamposExtra()
    Dim ws As Worksheet, r As Long, nom As String, k As Long, tipo As String
    Set mExtraNom = New Collection
    mExtraN = 0: mRegN = 0
    ReDim mExtraTit(1 To 300)
    ReDim mRegCampo(1 To 300): ReDim mRegTipo(1 To 300): ReDim mRegOrigen(1 To 300)
    ReDim mRegTabla(1 To 300): ReDim mRegLlaveTab(1 To 300): ReDim mRegColTab(1 To 300)
    ReDim mRegSobre(1 To 300): ReDim mRegLlenas(1 To 300): ReDim mRegIdx(1 To 300)
    Set ws = ObtenerHoja(HOJA_CAMPOS)
    For r = 2 To UltimaFila(ws)
        If mRegN >= 300 Then Exit For
        nom = Trim(ValorATexto(ws.Cells(r, 2).Value))
        tipo = UCase(Trim(ValorATexto(ws.Cells(r, 3).Value)))
        If nom <> "" And UCase(Left(Trim(ValorATexto(ws.Cells(r, 1).Value)) & "S", 1)) = "S" Then
            If tipo <> "CAMPO" And tipo <> "FIJO" And tipo <> "CRUCE" Then
                Registrar "AVISO", "", 0, "CAMPOS_EXTRA fila " & r & ": tipo '" & tipo & "' no válido (use CAMPO, FIJO o CRUCE); se ignora."
            Else
                k = ExtraIdx(Norm(nom))
                If k = 0 Then
                    mExtraN = mExtraN + 1
                    k = mExtraN
                    mExtraTit(k) = nom
                    mExtraNom.Add CStr(k), Norm(nom)
                End If
                mRegN = mRegN + 1
                mRegCampo(mRegN) = k
                mRegTipo(mRegN) = tipo
                mRegOrigen(mRegN) = Trim(ValorATexto(ws.Cells(r, 4).Value))
                mRegTabla(mRegN) = Trim(ValorATexto(ws.Cells(r, 5).Value))
                mRegLlaveTab(mRegN) = Trim(ValorATexto(ws.Cells(r, 6).Value))
                mRegColTab(mRegN) = Trim(ValorATexto(ws.Cells(r, 7).Value))
                mRegSobre(mRegN) = (UCase(Left(Trim(ValorATexto(ws.Cells(r, 8).Value)) & "N", 1)) = "S")
            End If
        End If
    Next r
End Sub

Private Function ExtraIdx(ByVal clave As String) As Long
    Dim v As String
    If mExtraNom Is Nothing Then Exit Function
    On Error Resume Next
    v = mExtraNom.Item(clave)
    On Error GoTo 0
    If v <> "" Then ExtraIdx = CLng(v)
End Function

' Carga las tablas de cruce y arma un índice (llave -> valor) por regla.
Private Sub PrepararCruces()
    Dim i As Long, j As Long, hechas As Collection, tabla As String
    Dim docs As Collection, rutas As Collection, d As Variant
    Set hechas = New Collection
    Set docs = New Collection
    Set rutas = New Collection
    For i = 1 To mRegN
        If mRegTipo(i) = "CRUCE" Then
            tabla = UCase(mRegTabla(i))
            If Not ExisteClave(hechas, tabla) Then
                hechas.Add "1", tabla
                If CargarTabla(mRegTabla(i), docs, rutas) Then
                    For j = i To mRegN
                        If mRegTipo(j) = "CRUCE" And UCase(mRegTabla(j)) = tabla Then IndexarRegla j
                    Next j
                End If
            End If
        End If
    Next i
    ' Cerrar archivos externos abiertos
    On Error Resume Next
    For Each d In docs
        d.close(True)
    Next d
    On Error GoTo 0
    mTabTmp = Empty
End Sub

' Deja la tabla en mTabTmp (1..n, 1..m) y su fila de encabezado en mTabEnc.
Private Function CargarTabla(ByVal nombre As String, ByVal docs As Collection, ByVal rutas As Collection) As Boolean
    Dim ws As Worksheet, r As Long, archivo As String, hoja As String, filaEnc As Long, encontrada As Boolean
    Dim doc As Object, sh As Object, cur As Object, arr As Variant, ultR As Long, ultC As Long, c As Long, ruta As String
    Dim tmp() As Variant, fp As Object

    Set ws = ObtenerHoja(HOJA_TABLAS)
    For r = 2 To UltimaFila(ws)
        If UCase(Trim(ValorATexto(ws.Cells(r, 1).Value))) = UCase(nombre) Then
            archivo = Trim(ValorATexto(ws.Cells(r, 2).Value))
            hoja = Trim(ValorATexto(ws.Cells(r, 3).Value))
            filaEnc = Val(ValorATexto(ws.Cells(r, 4).Value))
            encontrada = True
            Exit For
        End If
    Next r
    If Not encontrada Then
        RegistrarUnico "ERROR", "", 0, "La tabla '" & nombre & "' no está definida en la hoja TABLAS; sus cruces se omiten."
        Exit Function
    End If
    If filaEnc < 1 Then filaEnc = 1
    If hoja = "" Then hoja = nombre

    On Error GoTo ErrTabla
    If archivo = "" Then
        ' Hoja de este mismo libro
        Set sh = ThisComponent.getSheets().getByName(hoja)
    Else
        If archivo = "?" Then
            ' Pedir el archivo al usuario (una vez por proceso)
            ruta = ""
            On Error Resume Next
            ruta = rutas.Item("?" & UCase(nombre))
            On Error GoTo ErrTabla
            If ruta = "" Then
                If mSilencioso Then
                    RegistrarUnico "AVISO", "", 0, "Tabla '" & nombre & "': ARCHIVO = ? y el proceso es automático; se omite."
                    Exit Function
                End If
                Set fp = CreateUnoService("com.sun.star.ui.dialogs.FilePicker")
                fp.setTitle("Archivo para la tabla " & nombre & " (hoja " & hoja & ")  -  Cancelar = omitir")
                fp.appendFilter("Hojas de cálculo", "*.xlsx;*.xls;*.xlsm;*.ods;*.csv")
                If fp.execute() <> 1 Then
                    RegistrarUnico "AVISO", "", 0, "Tabla '" & nombre & "': no se eligió archivo; sus cruces se omiten."
                    Exit Function
                End If
                ruta = ConvertFromURL(fp.getFiles()(0))
                rutas.Add ruta, "?" & UCase(nombre)
            End If
        Else
            ruta = archivo
        End If
        If Not ExisteClave(rutas, "D" & ruta) Then
            Set doc = AbrirOculto(ruta)
            docs.Add doc
            rutas.Add CStr(docs.Count), "D" & ruta
        End If
        Set doc = docs.Item(CLng(rutas.Item("D" & ruta)))
        Set sh = doc.getSheets().getByName(hoja)
    End If

    Set cur = sh.createCursor()
    cur.gotoEndOfUsedArea(False)
    ultR = cur.getRangeAddress().EndRow
    ultC = cur.getRangeAddress().EndColumn
    arr = sh.getCellRangeByPosition(0, 0, ultC, ultR).getDataArray()
    ReDim tmp(1 To ultR + 1, 1 To ultC + 1)
    For r = 0 To ultR
        For c = 0 To ultC
            tmp(r + 1, c + 1) = arr(r)(c)
        Next c
    Next r
    mTabTmp = tmp
    mTabEnc = filaEnc
    mTabNombre = nombre
    Registrar "INFO", "", 0, "Tabla '" & nombre & "' cargada (" & (ultR + 1 - filaEnc) & " filas) desde " & IIf(archivo = "", "este libro", ruta) & ", hoja " & hoja & "."
    CargarTabla = True
    Exit Function

ErrTabla:
    RegistrarUnico "ERROR", "", 0, "No se pudo cargar la tabla '" & nombre & "' (archivo '" & archivo & "', hoja '" & hoja & "'): " & Err.Description
End Function

' Índice de la regla i con la tabla que está en mTabTmp.
Private Sub IndexarRegla(ByVal i As Long)
    Dim llaves() As String, cols() As Long, j As Long, c As Long, r As Long, colRet As Long
    Dim idx As Collection, k As String, v As String, parte As String, ok As Boolean
    llaves = Split(mRegLlaveTab(i), "+")
    ReDim cols(0 To UBound(llaves))
    For j = 0 To UBound(llaves)
        cols(j) = ColumnaTabla(Trim(llaves(j)))
        If cols(j) = 0 Then
            RegistrarUnico "ERROR", "", 0, "Tabla '" & mTabNombre & "': no existe la columna llave '" & Trim(llaves(j)) & "' (regla del campo " & mExtraTit(mRegCampo(i)) & ")."
            Exit Sub
        End If
    Next j
    colRet = ColumnaTabla(mRegColTab(i))
    If colRet = 0 Then
        RegistrarUnico "ERROR", "", 0, "Tabla '" & mTabNombre & "': no existe la columna '" & mRegColTab(i) & "' (regla del campo " & mExtraTit(mRegCampo(i)) & ")."
        Exit Sub
    End If
    Set idx = New Collection
    For r = mTabEnc + 1 To UBound(mTabTmp, 1)
        k = "": ok = True
        For j = 0 To UBound(cols)
            parte = LlaveTxt(mTabTmp(r, cols(j)))
            If parte = "" Then ok = False: Exit For
            k = k & "|" & parte
        Next j
        If ok Then
            v = Trim(ValorATexto(mTabTmp(r, colRet)))
            If v <> "" Then
                If Not ExisteClave(idx, "K" & k) Then idx.Add v, "K" & k
            End If
        End If
    Next r
    Set mRegIdx(i) = idx
End Sub

Private Function ColumnaTabla(ByVal nombre As String) As Long
    Dim c As Long, objetivo As String
    objetivo = Norm(nombre)
    If objetivo = "" Then Exit Function
    For c = 1 To UBound(mTabTmp, 2)
        If Norm(ValorATexto(mTabTmp(mTabEnc, c))) = objetivo Then ColumnaTabla = c: Exit Function
    Next c
End Function

' Texto comparable para llaves: sin espacios extremos y en mayúsculas.
Private Function LlaveTxt(ByVal v As Variant) As String
    LlaveTxt = UCase(Trim(ValorATexto(v)))
End Function

' Aplica todas las reglas de CAMPOS_EXTRA a cada fila del informe.
Private Sub Enriquecer()
    Dim r As Long, i As Long, k As Long, v As String, partes() As String, j As Long, llave As String, parte As String
    If mExtraN = 0 Then Exit Sub
    ReDim mExtra(1 To mUltFila, 1 To mExtraN)
    For r = mFilaEnc + 1 To mUltFila
        For i = 1 To mRegN
            k = mRegCampo(i)
            If Not mRegSobre(i) Then
                If Txt(r, Norm(mExtraTit(k))) <> "" Then GoTo SiguienteRegla
            End If
            v = ""
            Select Case mRegTipo(i)
                Case "FIJO"
                    v = mRegOrigen(i)
                Case "CAMPO"
                    partes = Split(mRegOrigen(i), "|")
                    For j = 0 To UBound(partes)
                        v = CampoTxt(r, Norm(partes(j)))
                        If v <> "" Then Exit For
                    Next j
                Case "CRUCE"
                    If Not mRegIdx(i) Is Nothing Then
                        partes = Split(mRegOrigen(i), "+")
                        llave = ""
                        For j = 0 To UBound(partes)
                            parte = UCase(CampoTxt(r, Norm(partes(j))))
                            If parte = "" Then llave = "": Exit For
                            llave = llave & "|" & parte
                        Next j
                        If llave <> "" Then
                            On Error Resume Next
                            v = mRegIdx(i).Item("K" & llave)
                            On Error GoTo 0
                        End If
                    End If
            End Select
            If v <> "" Then
                mExtra(r, k) = v
                mRegLlenas(i) = mRegLlenas(i) + 1
            End If
SiguienteRegla:
        Next i
    Next r
    For i = 1 To mRegN
        Registrar "INFO", "", 0, "Campo extra '" & mExtraTit(mRegCampo(i)) & "' (" & mRegTipo(i) & _
                  IIf(mRegTipo(i) = "CRUCE", " con " & mRegTabla(i), "") & "): completó " & mRegLlenas(i) & " filas."
    Next i
End Sub

'==============================================================================
'  >>> MAPEO 6b  MODALIDAD Y RÉGIMEN POR EMPRESA / CONTRATO (hoja MODALIDADES)
'  Columnas: EMPRESA (código o parte del nombre; vacío = cualquiera) |
'  TEXTO EN CONTRATO (partes unidas con +; todas deben aparecer) |
'  MODALIDAD (CAPITA / EVENTO) | REGIMEN (vacío = según tipoUsuario).
'  Gana la primera fila que coincida.
'==============================================================================
Private Sub CargarModalidades()
    Dim ws As Worksheet, r As Long, emp As String, txt As String, m As String
    mModN = 0
    ReDim mModEmp(1 To 300): ReDim mModTxt(1 To 300): ReDim mModMod(1 To 300): ReDim mModReg(1 To 300)
    Set ws = ObtenerHoja(HOJA_MODALIDADES)
    For r = 2 To UltimaFila(ws)
        If mModN >= 300 Then Exit For
        emp = Mayus(ValorATexto(ws.Cells(r, 1).Value))
        txt = Mayus(ValorATexto(ws.Cells(r, 2).Value))
        m = Norm(ValorATexto(ws.Cells(r, 3).Value))
        If m <> "" Then
            mModN = mModN + 1
            mModEmp(mModN) = emp
            mModTxt(mModN) = txt
            If InStr(m, "capit") > 0 Then mModMod(mModN) = "CAPITA" Else mModMod(mModN) = "EVENTO"
            mModReg(mModN) = UCase(NombreSeguro(Trim(ValorATexto(ws.Cells(r, 4).Value))))
            If mModReg(mModN) = "SIN_NOMBRE" Then mModReg(mModN) = ""
        End If
    Next r
End Sub

' Índice de la regla de MODALIDADES que aplica a la fila (0 = ninguna).
Private Function ReglaFila(ByVal r As Long) As Long
    Dim i As Long, j As Long, cod As String, emp As String, con As String, partes() As String, ok As Boolean
    If mFilaRegla(r) >= 0 Then ReglaFila = mFilaRegla(r): Exit Function
    cod = Mayus(Txt(r, "codigoempresa"))
    emp = Mayus(Txt(r, "empresa"))
    con = Mayus(Txt(r, "contrato") & " " & Txt(r, "modalidad"))
    For i = 1 To mModN
        ok = True
        If mModEmp(i) <> "" Then ok = (cod = mModEmp(i) Or InStr(emp, mModEmp(i)) > 0)
        If ok And mModTxt(i) <> "" Then
            partes = Split(mModTxt(i), "+")
            For j = 0 To UBound(partes)
                If Trim(partes(j)) <> "" Then
                    If InStr(con, Trim(partes(j))) = 0 Then ok = False: Exit For
                End If
            Next j
        End If
        If ok Then
            mFilaRegla(r) = i
            ReglaFila = i
            Exit Function
        End If
    Next i
    mFilaRegla(r) = 0
End Function

' Mayúsculas sin tildes y sin espacios dobles (para comparar textos).
Private Function Mayus(ByVal s As String) As String
    s = UCase(Trim(Replace(s, ChrW(160), " ")))
    s = Replace(s, ChrW(193), "A"): s = Replace(s, ChrW(201), "E"): s = Replace(s, ChrW(205), "I")
    s = Replace(s, ChrW(211), "O"): s = Replace(s, ChrW(218), "U"): s = Replace(s, ChrW(220), "U")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    Mayus = s
End Function

'==============================================================================
'  >>> MAPEO 1  ARCHIVOS EXCEL (hoja COLUMNAS)
'  ARCHIVO   : CONSOLIDADO, AUDITORIA o FACTURA
'  ENCABEZADO: título de la columna en el Excel
'  CAMPO     : campo calculado (MAPEO 0), campo extra, encabezado del
'              informe, o una fórmula con {ENCABEZADO} si FORMATO = FORMULA
'              (escríbala SIN el "=" inicial: {CANTIDAD ENTREGADA}-{CANTIDAD ORDENADA})
'  FORMATO   : TEXTO, NUMERO, MONEDA, FECHA, FECHAHORA o FORMULA
'==============================================================================
Private Sub CargarColumnasSalida()
    Dim ws As Worksheet, r As Long, arch As String, tit As String, fmt As String, cam As String
    mSalN = 0
    ReDim mSalArch(1 To 600): ReDim mSalTit(1 To 600): ReDim mSalCampo(1 To 600): ReDim mSalFmt(1 To 600)
    Set ws = ObtenerHoja(HOJA_COLUMNAS)
    For r = 2 To UltimaFila(ws)
        If mSalN >= 600 Then Exit For
        arch = UCase(Trim(ValorATexto(ws.Cells(r, 1).Value)))
        tit = Trim(ValorATexto(ws.Cells(r, 2).Value))
        cam = Trim(ValorATexto(ws.Cells(r, 3).Formula))   ' .Formula: conserva el texto si alguien escribió "=..."
        fmt = UCase(Trim(ValorATexto(ws.Cells(r, 4).Value)))
        If arch <> "" And tit <> "" Then
            mSalN = mSalN + 1
            mSalArch(mSalN) = Norm(arch)
            mSalTit(mSalN) = tit
            If Left(cam, 1) = "=" Then fmt = "FORMULA"
            If fmt = "FORMULA" And Left(cam, 1) = "=" Then cam = Mid(cam, 2)
            If fmt = "FORMULA" Then mSalCampo(mSalN) = cam Else mSalCampo(mSalN) = Norm(cam)
            mSalFmt(mSalN) = fmt
        End If
    Next r
End Sub

' Índices (0..n-1) de las columnas configuradas para un archivo.
Private Function ColumnasDe(ByVal archivo As String) As Variant
    Dim i As Long, n As Long, res() As Long
    archivo = Norm(archivo)
    For i = 1 To mSalN
        If mSalArch(i) = archivo Then n = n + 1
    Next i
    If n = 0 Then ColumnasDe = Empty: Exit Function
    ReDim res(0 To n - 1)
    n = 0
    For i = 1 To mSalN
        If mSalArch(i) = archivo Then res(n) = i: n = n + 1
    Next i
    ColumnasDe = res
End Function

'==============================================================================
'  A) LIBROS EXCEL DIVIDIDOS POR SEDE (consolidado, auditoría y por factura)
'==============================================================================
Private Function GenerarLibroPorSede(ByVal ruta As String, ByVal archivo As String, ByVal filas As Collection) As Boolean
    Dim doc As Object, hojas As Object, hoja As Object, grupos As Collection, sedes As Collection
    Dim s As Long, k As Long, usadas As Collection, nombre As String, cols As Variant

    cols = ColumnasDe(archivo)
    If IsEmpty(cols) Then
        RegistrarUnico "AVISO", "", 0, "La hoja COLUMNAS no tiene columnas para el archivo " & archivo & "; no se genera."
        Exit Function
    End If
    Set grupos = Agrupar(filas, "SEDE", sedes)
    Set usadas = New Collection
    Set doc = StarDesktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, Array(PV("Hidden", True)))
    Set mDocTmp = doc
    Set hojas = doc.getSheets()
    For s = 1 To grupos.Count
        nombre = NombreHojaUnico(NombrePestana(CStr(sedes.Item(s))), usadas)
        If s = 1 Then
            Set hoja = hojas.getByIndex(0)
            hoja.setName(nombre)
        Else
            hojas.insertNewByName(nombre, hojas.getCount())
            Set hoja = hojas.getByName(nombre)
        End If
        If Not ExisteClave(usadas, UCase(nombre)) Then usadas.Add nombre, UCase(nombre)
        EscribirHojaSede doc, hoja, grupos.Item(s), cols
    Next s
    For k = hojas.getCount() - 1 To 0 Step -1
        nombre = hojas.getByIndex(k).getName()
        If Not ExisteClave(usadas, UCase(nombre)) Then hojas.removeByName(nombre)
    Next k
    doc.storeToURL(ConvertToURL(ruta), Array(PV("FilterName", "Calc MS Excel 2007 XML"), PV("Overwrite", True)))
    doc.close(True)
    Set mDocTmp = Nothing
    GenerarLibroPorSede = True
End Function

Private Sub EscribirHojaSede(ByVal doc As Object, ByVal hoja As Object, ByVal filas As Collection, ByVal cols As Variant)
    Dim datos() As Variant, encArr() As Variant, plantillas() As String
    Dim i As Long, j As Long, nC As Long, n As Long, f As Variant, fmt As String
    Dim rng As Object, colsHoja As Object, dbr As Object

    nC = UBound(cols) + 1
    n = filas.Count
    ReDim datos(0 To n)
    ReDim encArr(0 To nC - 1)
    ReDim plantillas(0 To nC - 1)
    For j = 0 To nC - 1
        encArr(j) = mSalTit(cols(j))
        If mSalFmt(cols(j)) = "FORMULA" Then plantillas(j) = PrepararFormula(mSalCampo(cols(j)), cols)
    Next j
    datos(0) = encArr
    i = 0
    For Each f In filas
        i = i + 1
        datos(i) = FilaSalida(CLng(f), cols, nC)
    Next f

    ' Formatos ANTES de escribir (las columnas de texto conservan ceros y guiones)
    Set colsHoja = hoja.getColumns()
    For j = 0 To nC - 1
        fmt = mSalFmt(cols(j))
        Select Case fmt
            Case "NUMERO", "FORMULA"
            Case "MONEDA": colsHoja.getByIndex(j).NumberFormat = ClaveFormato(doc, "#,##0")
            Case "FECHA": colsHoja.getByIndex(j).NumberFormat = ClaveFormato(doc, UCase(Cfg("FORMATO_FECHA_EXCEL", "m/d/yyyy")))
            Case "FECHAHORA": colsHoja.getByIndex(j).NumberFormat = ClaveFormato(doc, "YYYY-MM-DD HH:MM")
            Case Else: colsHoja.getByIndex(j).NumberFormat = ClaveFormato(doc, "@")
        End Select
    Next j

    Set rng = hoja.getCellRangeByPosition(0, 0, nC - 1, n)
    rng.setDataArray(datos)
    For j = 0 To nC - 1
        If plantillas(j) <> "" Then
            For i = 1 To n
                hoja.getCellByPosition(j, i).setFormula(Replace(plantillas(j), "#F#", CStr(i + 1)))
            Next i
        End If
    Next j

    With hoja.getCellRangeByPosition(0, 0, nC - 1, 0)
        .CharWeight = 150
        .CharColor = 16777215          ' blanco
        .CellBackColor = 2051705       ' azul #1F4E79
        .IsTextWrapped = True
    End With
    rng.getColumns().OptimalWidth = True
    On Error Resume Next
    Set dbr = doc.getPropertyValue("UnnamedDatabaseRanges")
    dbr.setByTable(rng.getRangeAddress())
    dbr.getByTable(rng.getRangeAddress().Sheet).AutoFilter = True
    On Error GoTo 0
End Sub

' Fila nueva (0..nC-1) con los valores ya convertidos según FORMATO.
Private Function FilaSalida(ByVal r As Long, ByVal cols As Variant, ByVal nC As Long) As Variant
    Dim salida() As Variant, j As Long, v As Variant, f As Variant
    ReDim salida(0 To nC - 1)
    For j = 0 To nC - 1
        Select Case mSalFmt(cols(j))
            Case "FORMULA"
                v = 0
            Case "NUMERO", "MONEDA"
                v = Campo(r, mSalCampo(cols(j)))
                Select Case VarType(v)
                    Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency
                    Case Else
                        v = NumONada(ValorATexto(v))
                        If IsEmpty(v) Then v = ""
                End Select
            Case "FECHA", "FECHAHORA"
                f = AFecha(Campo(r, mSalCampo(cols(j))))
                If IsEmpty(f) Then
                    v = ""
                ElseIf mSalFmt(cols(j)) = "FECHA" Then
                    v = CDbl(Int(CDbl(f)))
                Else
                    v = CDbl(f)
                End If
            Case Else
                v = ValorATexto(Campo(r, mSalCampo(cols(j))))
        End Select
        salida(j) = v
    Next j
    FilaSalida = salida
End Function

' "{CANTIDAD ENTREGADA}-{CANTIDAD ORDENADA}"  ->  "=Q#F#-P#F#"
Private Function PrepararFormula(ByVal plantilla As String, ByVal cols As Variant) As String
    Dim j As Long, s As String
    s = plantilla
    For j = 0 To UBound(cols)
        s = ReemplazarTexto(s, "{" & mSalTit(cols(j)) & "}", LetraColumna(j + 1) & "#F#")
    Next j
    If InStr(s, "{") > 0 Then RegistrarUnico "AVISO", "", 0, "Fórmula '" & plantilla & "': hay {encabezados} que no existen en el mismo archivo."
    If Left(s, 1) <> "=" Then s = "=" & s
    PrepararFormula = s
End Function

' Reemplazo sin distinguir mayúsculas/minúsculas (portable).
Private Function ReemplazarTexto(ByVal s As String, ByVal buscar As String, ByVal nuevo As String) As String
    Dim p As Long
    p = InStr(1, UCase(s), UCase(buscar))
    Do While p > 0
        s = Left(s, p - 1) & nuevo & Mid(s, p + Len(buscar))
        p = InStr(p + Len(nuevo), UCase(s), UCase(buscar))
    Loop
    ReemplazarTexto = s
End Function

Private Function LetraColumna(ByVal n As Long) As String
    Dim s As String
    Do While n > 0
        s = Chr(65 + ((n - 1) Mod 26)) & s
        n = (n - 1) \ 26
    Loop
    LetraColumna = s
End Function

' Consolidado y auditoría de todo el informe (una hoja por sede).
Private Sub GenerarArchivosGlobales(ByVal raiz As String)
    Dim f As Variant, d As Variant, dMin As Double, dMax As Double, rango As String
    If mTodas Is Nothing Then Exit Sub
    If mTodas.Count = 0 Then Exit Sub
    For Each f In mTodas
        d = FechaServicioFila(CLng(f))
        If Not IsEmpty(d) Then
            If dMin = 0 Or Int(CDbl(d)) < dMin Then dMin = Int(CDbl(d))
            If Int(CDbl(d)) > dMax Then dMax = Int(CDbl(d))
        End If
    Next f
    If dMin > 0 Then rango = "_" & FmtF(dMin) & "_AL_" & FmtF(dMax)
    On Error GoTo ErrGlobal
    If SiCfg("GENERAR_CONSOLIDADO") Then
        If GenerarLibroPorSede(raiz & mSep & NombreSeguro(Cfg("NOMBRE_CONSOLIDADO", "CONSOLIDADO") & rango) & ".xlsx", "CONSOLIDADO", mTodas) Then nConsol = nConsol + 1
    End If
    If SiCfg("GENERAR_AUDITORIA") Then
        If GenerarLibroPorSede(raiz & mSep & NombreSeguro(Cfg("NOMBRE_AUDITORIA", "AUDITORIA") & rango) & ".xlsx", "AUDITORIA", mTodas) Then nAudit = nAudit + 1
    End If
    Exit Sub
ErrGlobal:
    nErr = nErr + 1
    Registrar "ERROR", "", 0, "Error generando consolidado/auditoría: " & Err.Description
    On Error Resume Next
    If Not mDocTmp Is Nothing Then mDocTmp.close(True)
    Set mDocTmp = Nothing
End Sub

' Abre un archivo oculto y de solo lectura (detecta .xls que en realidad es HTML).
Private Function AbrirOculto(ByVal ruta As String) As Object
    If EsHtml(ruta) Then
        Set AbrirOculto = StarDesktop.loadComponentFromURL(ConvertToURL(ruta), "_blank", 0, _
            Array(PV("Hidden", True), PV("ReadOnly", True), PV("FilterName", "calc_HTML_WebQuery")))
    Else
        Set AbrirOculto = StarDesktop.loadComponentFromURL(ConvertToURL(ruta), "_blank", 0, _
            Array(PV("Hidden", True), PV("ReadOnly", True)))
    End If
End Function

' Muchos sistemas exportan "Excel" que en realidad es una página HTML.
Private Function EsHtml(ByVal ruta As String) As Boolean
    Dim sfa As Object, entrada As Object, tis As Object, s As String, i As Long
    On Error GoTo Fin
    Set sfa = CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
    Set entrada = sfa.openFileRead(ConvertToURL(ruta))
    Set tis = CreateUnoService("com.sun.star.io.TextInputStream")
    tis.setInputStream(entrada)
    tis.setEncoding("ISO-8859-1")
    For i = 1 To 5
        If tis.isEOF() Then Exit For
        s = s & LCase(tis.readLine())
        If Len(s) > 2000 Then Exit For
    Next i
    tis.closeInput()
    EsHtml = (InStr(s, "<html") > 0 Or InStr(s, "<table") > 0 Or InStr(s, "<!doctype html") > 0)
Fin:
End Function

' Cuántas celdas con dato real (no vacías ni "0") tiene una columna.
Private Function ConDatos(ByVal c As Long) As Long
    Dim r As Long, t As String
    For r = mFilaEnc + 1 To mUltFila
        t = ValorATexto(mDatos(r, c))
        If t <> "" And t <> "0" Then ConDatos = ConDatos + 1
    Next r
End Function

'==============================================================================
'  B) JSON FEV-RIPS
'==============================================================================

'------------------------------------------------------------------------------
'  >>> MAPEO 5  ENCABEZADO DE LA FACTURA (transaccion)
'------------------------------------------------------------------------------
Private Function JsonFactura(ByVal fac As String, ByVal filas As Collection) As String
    Dim pacientes As Collection, etiq As Collection, usuarios As String, p As Long
    Dim a As String, numFac As String

    Set pacientes = Agrupar(filas, "PACIENTE", etiq)
    For p = 1 To pacientes.Count
        AgregarItem usuarios, JsonUsuario(pacientes.Item(p), p, 2)
    Next p

    numFac = fac
    If NumeroFactura(filas.Item(1)) = "" Then numFac = ""       ' filas sin factura

    a = ""
    KV a, "numDocumentoIdObligado", JStr(Cfg("NIT_OBLIGADO", ""))
    KV a, "numFactura", JStr(numFac)
    KV a, "tipoNota", "null"
    KV a, "numNota", "null"
    KV a, "usuarios", ArrJson(usuarios, 1)
    JsonFactura = Obj(a, 0)
End Function

'------------------------------------------------------------------------------
'  >>> MAPEO 2  USUARIO
'------------------------------------------------------------------------------
Private Function JsonUsuario(ByVal filas As Collection, ByVal consecutivo As Long, ByVal nivel As Long) As String
    Dim r As Long, f As Variant, a As String
    Dim meds As String, nm As Long, otros As String, no As Long
    Dim s As String

    r = filas.Item(1)

    ' Servicios del usuario (consecutivo independiente por tipo de servicio)
    For Each f In filas
        If EsMedicamento(CLng(f)) Then
            nm = nm + 1
            AgregarItem meds, JsonMedicamento(CLng(f), nm, nivel + 3)
        Else
            no = no + 1
            AgregarItem otros, JsonOtroServicio(CLng(f), no, nivel + 3)
        End If
    Next f
    If nm > 0 Then KV s, "medicamentos", ArrJson(meds, nivel + 2)
    If no > 0 Then KV s, "otrosServicios", ArrJson(otros, nivel + 2)

    a = ""
    KV a, "tipoDocumentoIdentificacion", JStr(UCase(Txt(r, "tipodocumento")))
    KV a, "numDocumentoIdentificacion", JStr(Txt(r, "nrodocumento"))
    KV a, "tipoUsuario", JStr(TipoUsuario(r))
    KV a, "fechaNacimiento", JStr(FmtF(AFecha(Valor(r, "fechanacimiento"))))
    KV a, "codSexo", JStr(UCase(Left(Txt(r, "sexo"), 1)))
    KV a, "codPaisResidencia", JStr(TxtOCfg(r, "codpaisresidencia", "COD_PAIS_RESIDENCIA"))
    KV a, "codMunicipioResidencia", JStr(TxtOCfg(r, "codmunicipioresidencia", "COD_MUNICIPIO_RESIDENCIA"))
    KV a, "codZonaTerritorialResidencia", JStr(TxtOCfg(r, "codzonaterritorialresidencia", "COD_ZONA_RESIDENCIA"))
    KV a, "incapacidad", JStr(Cfg("INCAPACIDAD", "NO"))
    KV a, "codPaisOrigen", JStr(TxtOCfg(r, "codpaisorigen", "COD_PAIS_ORIGEN"))
    If SiCfg("INCLUIR_REGISTRO_SIRAS") Then KV a, "registroSIRAS", JStr(TxtAlt(r, "registrosiras"))
    KV a, "consecutivo", CStr(consecutivo)
    KV a, "servicios", Obj(s, nivel + 1)
    JsonUsuario = Obj(a, nivel)
End Function

'------------------------------------------------------------------------------
'  >>> MAPEO 3  MEDICAMENTOS
'------------------------------------------------------------------------------
Private Function JsonMedicamento(ByVal r As Long, ByVal consecutivo As Long, ByVal nivel As Long) As String
    Dim a As String, docProf As String, cie11 As Boolean
    a = ""
    cie11 = SiCfg("INCLUIR_CAMPOS_CIE11")
    docProf = DocProfesional(r)

    KV a, "codPrestador", JStr(Cfg("COD_PRESTADOR", ""))
    If SiCfg("INCLUIR_NUMAUTORIZACION_MEDICAMENTOS") Then KV a, "numAutorizacion", JStr(Autorizacion(r))
    KV a, "idMIPRES", JStr(TxtAlt(r, "idmipres|mipres"))
    KV a, "fechaDispensAdmon", JStr(FechaHoraServicio(r))
    KV a, "codDiagnosticoPrincipal", JStr(Diagnostico(r))
    If cie11 Then
        KV a, "codDiagnosticoPrincipalECIE11", "null"
        KV a, "nomCodDiagnosticoPrincipalECIE11", "null"
    End If
    KV a, "codDiagnosticoRelacionado", JStr(TxtAlt(r, "coddiagnosticorelacionado|diagnosticorelacionado"))
    If cie11 Then
        KV a, "codDiagnosticoRelacionadoCIE11", "null"
        KV a, "nomCodDiagnosticoRelacionadoCIE11", "null"
    End If
    KV a, "tipoMedicamento", JStr(TxtOCfg(r, "tipomedicamento", "TIPO_MEDICAMENTO"))
    KV a, "codTecnologiaSalud", JStr(Txt(r, "cum"))
    KV a, "nomTecnologiaSalud", JStr(Txt(r, "cargo"))
    KV a, "concentracionMedicamento", JNum(TxtAlt(r, "concentracionmedicamento|concentracion"))
    KV a, "unidadMedida", JNum(TxtAlt(r, "unidadmedida"))
    KV a, "formaFarmaceutica", JStr(TxtAlt(r, "formafarmaceutica"))
    KV a, "unidadMinDispensa", JNum(TxtOCfg(r, "unidadmindispensacion|unidadmindispensa|unidadminimadispensacion", "UNIDAD_MIN_DISPENSA_DEFECTO"))
    KV a, "cantidadMedicamento", JNum(Txt(r, "cantidadservicio"))
    KV a, "diasTratamiento", JNum(TxtOCfg(r, "diastratamiento", "DIAS_TRATAMIENTO_DEFECTO"))
    If docProf <> "" Then
        KV a, "tipoDocumentoIdentificacion", JStr(Cfg("TIPO_DOC_PROFESIONAL", "CC"))
    Else
        KV a, "tipoDocumentoIdentificacion", "null"
    End If
    KV a, "numDocumentoIdentificacion", JStr(docProf)
    KV a, "vrUnitMedicamento", JNum(Txt(r, "valorunitario"))
    KV a, "vrDispensacion", JNum(Cfg("VALOR_DISPENSACION", "0"))
    KV a, "vrServicio", JNum(ValorTotal(r))
    KV a, "conceptoRecaudo", JStr(Cfg("CONCEPTO_RECAUDO", "05"))
    KV a, "valorPagoModerador", JNum(Cfg("VALOR_PAGO_MODERADOR", "0"))
    KV a, "numFEVPagoModerador", "null"
    If SiCfg("INCLUIR_CODIGO_VIDA") Then KV a, "codigoVIDA", "null"
    KV a, "consecutivo", CStr(consecutivo)
    JsonMedicamento = Obj(a, nivel)
End Function

'------------------------------------------------------------------------------
'  >>> MAPEO 4  OTROS SERVICIOS (insumos, dispositivos y lo que no tenga CUM)
'------------------------------------------------------------------------------
Private Function JsonOtroServicio(ByVal r As Long, ByVal consecutivo As Long, ByVal nivel As Long) As String
    Dim a As String, docProf As String, cod As String
    a = ""
    docProf = DocProfesional(r)
    cod = Txt(r, "codigoproccodigoarticulo")
    If cod = "" Then cod = Txt(r, "cups")
    If cod = "" Then cod = Txt(r, "cum")

    KV a, "codPrestador", JStr(Cfg("COD_PRESTADOR", ""))
    KV a, "numAutorizacion", JStr(Autorizacion(r))
    KV a, "idMIPRES", JStr(TxtAlt(r, "idmipres|mipres"))
    KV a, "fechaSuministroTecnologia", JStr(FechaHoraServicio(r))
    KV a, "tipoOS", JStr(TxtOCfg(r, "tipoos", "TIPO_OS"))
    KV a, "codTecnologiaSalud", JStr(cod)
    KV a, "nomTecnologiaSalud", JStr(Txt(r, "cargo"))
    KV a, "cantidadOS", JNum(Txt(r, "cantidadservicio"))
    If docProf <> "" Then
        KV a, "tipoDocumentoIdentificacion", JStr(Cfg("TIPO_DOC_PROFESIONAL", "CC"))
    Else
        KV a, "tipoDocumentoIdentificacion", "null"
    End If
    KV a, "numDocumentoIdentificacion", JStr(docProf)
    KV a, "vrUnitOS", JNum(Txt(r, "valorunitario"))
    KV a, "vrDispensacion", JNum(Cfg("VALOR_DISPENSACION", "0"))
    KV a, "vrServicio", JNum(ValorTotal(r))
    KV a, "conceptoRecaudo", JStr(Cfg("CONCEPTO_RECAUDO", "05"))
    KV a, "valorPagoModerador", JNum(Cfg("VALOR_PAGO_MODERADOR", "0"))
    KV a, "numFEVPagoModerador", "null"
    If SiCfg("INCLUIR_CODIGO_VIDA") Then KV a, "codigoVIDA", "null"
    KV a, "consecutivo", CStr(consecutivo)
    JsonOtroServicio = Obj(a, nivel)
End Function

'==============================================================================
'  CAMPOS DERIVADOS
'==============================================================================
Private Function NombrePaciente(ByVal r As Long) As String
    Dim s As String
    s = Txt(r, "primernombre") & " " & Txt(r, "segundonombre") & " " & Txt(r, "primerapellido") & " " & Txt(r, "segundoapellido")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    NombrePaciente = Trim(s)
End Function

Private Function TipoUsuario(ByVal r As Long) As String
    Dim t As String
    t = Txt(r, "tipousuario")
    If t <> "" And IsNumeric(t) Then t = Right("0" & CStr(CLng(Val(t))), 2)
    TipoUsuario = t
End Function

Private Function Diagnostico(ByVal r As Long) As String
    Diagnostico = UCase(TxtOCfg(r, "codigodxi|codigodx|coddiagnosticoprincipal|diagnosticoprincipal|diagnostico|cie10", "DIAGNOSTICO_DEFECTO"))
End Function

Private Function DocProfesional(ByVal r As Long) As String
    DocProfesional = TxtOCfg(r, "cedulamedico|documentomedico|documentoprofesional|numdocumentoprofesional", "DOC_PROFESIONAL_DEFECTO")
End Function

Private Function Autorizacion(ByVal r As Long) As String
    Autorizacion = TxtAlt(r, "numautorizacion|numeroautorizacion|autorizacion")
End Function

' Valor total: columna Total Servicio; si está vacía, unitario x cantidad.
Private Function ValorTotal(ByVal r As Long) As Variant
    Dim t As Variant, u As Variant, c As Variant
    t = NumONada(Txt(r, "totalservicio"))
    If IsEmpty(t) Then
        u = NumONada(Txt(r, "valorunitario")): c = NumONada(Txt(r, "cantidadservicio"))
        If Not IsEmpty(u) And Not IsEmpty(c) Then t = u * c
    End If
    ValorTotal = t
End Function

' Fecha del servicio + hora (si la fecha no trae hora se usa hora_ing).
Private Function FechaHoraServicio(ByVal r As Long) As String
    Dim f As Variant, h As Double
    f = AFecha(Valor(r, "fechaservicio"))
    If IsEmpty(f) Then f = AFecha(Valor(r, "fechaingreso"))
    If IsEmpty(f) Then Exit Function
    h = CDbl(f) - Int(CDbl(f))
    If h = 0 Then h = AHora(Valor(r, "horaing"))
    FechaHoraServicio = FmtFH(Int(CDbl(f)) + h)
End Function

Private Function FechaHoraIngreso(ByVal r As Long) As String
    Dim f As Variant, h As Double
    f = AFecha(Valor(r, "fechaingreso"))
    If IsEmpty(f) Then Exit Function
    h = CDbl(f) - Int(CDbl(f))
    If h = 0 Then h = AHora(Valor(r, "horaing"))
    FechaHoraIngreso = FmtFH(Int(CDbl(f)) + h)
End Function

'==============================================================================
'  ACCESO A DATOS DE ENTRADA
'==============================================================================
Private Function ColIdx(ByVal clave As String) As Long
    On Error Resume Next
    ColIdx = mCols.Item(clave)
End Function

Private Function Valor(ByVal r As Long, ByVal clave As String) As Variant
    Dim c As Long
    c = ColIdx(clave)
    If c > 0 Then Valor = mDatos(r, c) Else Valor = Empty
End Function

' Valor de texto: primero el campo extra (CAMPOS_EXTRA) con ese nombre, si
' tiene dato; si no, la columna del informe.
Private Function Txt(ByVal r As Long, ByVal clave As String) As String
    Dim c As Long, k As Long
    If mExtraN > 0 Then
        k = ExtraIdx(clave)
        If k > 0 Then
            Txt = ValorATexto(mExtra(r, k))
            If Txt <> "" Then Exit Function
        End If
    End If
    c = ColIdx(clave)
    If c > 0 Then Txt = ValorATexto(mDatos(r, c))
End Function

' Primer valor no vacío entre varias columnas alternativas "a|b|c".
Private Function TxtAlt(ByVal r As Long, ByVal claves As String) As String
    Dim p() As String, i As Long
    p = Split(claves, "|")
    For i = LBound(p) To UBound(p)
        TxtAlt = Txt(r, p(i))
        If TxtAlt <> "" Then Exit Function
    Next i
End Function

' Columna de entrada si existe y tiene dato; si no, valor de CONFIG.
Private Function TxtOCfg(ByVal r As Long, ByVal claves As String, ByVal claveCfg As String) As String
    TxtOCfg = TxtAlt(r, claves)
    If TxtOCfg = "" Then TxtOCfg = Cfg(claveCfg, "")
End Function

Private Function FilaVacia(ByVal r As Long) As Boolean
    Dim c As Long
    For c = 1 To UBound(mDatos, 2)
        If ValorATexto(mDatos(r, c)) <> "" Then Exit Function
    Next c
    FilaVacia = True
End Function

Private Function ValorATexto(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbCurrency, vbInteger, vbLong, vbDecimal
            If v = Fix(v) And Abs(v) < 1E+15 Then
                ValorATexto = Format(v, "0")
            Else
                ValorATexto = NumTxt(CDbl(v))
            End If
        Case vbDate
            If CDbl(v) = Int(CDbl(v)) Then ValorATexto = FmtF(v) Else ValorATexto = FmtFH(v)
        Case vbBoolean
            If v Then ValorATexto = "SI" Else ValorATexto = "NO"
        Case Else
            ValorATexto = Trim(Replace(CStr(v), ChrW(160), " "))
    End Select
End Function

'==============================================================================
'  FECHAS, HORAS Y NÚMEROS (independientes de la configuración regional)
'==============================================================================
Private Function AFecha(ByVal v As Variant) As Variant
    AFecha = Empty
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            AFecha = v
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency
            If v > 0 Then AFecha = CDate(v)
        Case vbString
            AFecha = TextoAFecha(CStr(v))
    End Select
End Function

' Acepta aaaa-mm-dd, aaaa/mm/dd, m/d/aaaa o d/m/aaaa (según FORMATO_FECHA_ENTRADA),
' con hora opcional "h:mm", "h:mm:ss", "h:mm a. m.".
Private Function TextoAFecha(ByVal s As String) As Variant
    Dim p() As String, fTxt As String, hTxt As String, a As Long, m As Long, d As Long, pos As Long
    TextoAFecha = Empty
    s = Trim(s)
    If s = "" Then Exit Function
    pos = InStr(s, " ")
    If pos = 0 Then pos = InStr(s, "T")
    If pos > 0 Then
        fTxt = Left(s, pos - 1): hTxt = Trim(Mid(s, pos + 1))
    Else
        fTxt = s
    End If
    p = Split(Replace(Replace(fTxt, "-", "/"), ".", "/"), "/")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2))) Then Exit Function
    If Len(p(0)) = 4 Then
        a = CLng(p(0)): m = CLng(p(1)): d = CLng(p(2))
    ElseIf mFmtFecha = "DMY" Then
        d = CLng(p(0)): m = CLng(p(1)): a = CLng(p(2))
    Else
        m = CLng(p(0)): d = CLng(p(1)): a = CLng(p(2))
    End If
    If a < 100 Then a = a + 2000
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    TextoAFecha = CDate(CDbl(DateSerial(a, m, d)) + TextoAHora(hTxt))
End Function

Private Function AHora(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate, vbDouble, vbSingle
            AHora = CDbl(v) - Int(CDbl(v))
        Case vbString
            AHora = TextoAHora(CStr(v))
    End Select
End Function

Private Function TextoAHora(ByVal s As String) As Double
    Dim p() As String, h As Long, mi As Long, t As String, pm As Boolean, am As Boolean
    t = UCase(Replace(Replace(s, ".", ""), " ", ""))
    If t = "" Then Exit Function
    pm = (InStr(t, "PM") > 0): am = (InStr(t, "AM") > 0)
    t = Replace(Replace(t, "PM", ""), "AM", "")
    p = Split(t, ":")
    If UBound(p) < 1 Then Exit Function
    If Not (IsNumeric(p(0)) And IsNumeric(p(1))) Then Exit Function
    h = CLng(p(0)): mi = CLng(p(1))
    If pm And h < 12 Then h = h + 12
    If am And h = 12 Then h = 0
    If h > 23 Or mi > 59 Then Exit Function
    TextoAHora = (h * 60 + mi) / 1440#
End Function

' aaaa-mm-dd
Private Function FmtF(ByVal v As Variant) As String
    Dim d As Double
    If IsEmpty(v) Then Exit Function
    d = Int(CDbl(v))
    FmtF = Year(d) & "-" & Right("0" & Month(d), 2) & "-" & Right("0" & Day(d), 2)
End Function

' aaaa-mm-dd hh:mm
Private Function FmtFH(ByVal v As Variant) As String
    Dim d As Double, minutos As Long
    If IsEmpty(v) Then Exit Function
    d = Int(CDbl(v))
    minutos = CLng((CDbl(v) - d) * 1440#)
    If minutos >= 1440 Then d = d + 1: minutos = minutos - 1440
    FmtFH = FmtF(d) & " " & Right("0" & (minutos \ 60), 2) & ":" & Right("0" & (minutos Mod 60), 2)
End Function

' Convierte texto a número; Empty si no es número.
Private Function NumONada(ByVal s As String) As Variant
    NumONada = Empty
    s = Trim(Replace(Replace(s, "$", ""), " ", ""))
    If s = "" Then Exit Function
    If InStr(s, ",") > 0 And InStr(s, ".") > 0 Then
        If InStrRev(s, ",") > InStrRev(s, ".") Then
            s = Replace(s, ".", ""): s = Replace(s, ",", ".")   ' 1.234,56
        Else
            s = Replace(s, ",", "")                              ' 1,234.56
        End If
    ElseIf InStr(s, ",") > 0 Then
        s = Replace(s, ",", ".")
    End If
    If Not EsNumeroTexto(s) Then Exit Function
    NumONada = Val(s)
End Function

Private Function EsNumeroTexto(ByVal s As String) As Boolean
    Dim i As Long, ch As String, puntos As Long
    If s = "" Then Exit Function
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch = "." Then
            puntos = puntos + 1
        ElseIf ch = "-" Then
            If i > 1 Then Exit Function
        ElseIf ch < "0" Or ch > "9" Then
            Exit Function
        End If
    Next i
    EsNumeroTexto = (puntos <= 1 And s <> "-" And s <> ".")
End Function

' Número con punto decimal (formato JSON), sin depender de la región.
Private Function NumTxt(ByVal d As Double) As String
    Dim s As String
    d = Round(d, 4)
    s = Trim(Str(d))
    If Left(s, 1) = "." Then s = "0" & s
    If Left(s, 2) = "-." Then s = "-0" & Mid(s, 2)
    NumTxt = s
End Function

'==============================================================================
'  CONSTRUCCIÓN DE JSON (sin librerías)
'==============================================================================
' Los objetos y listas se arman en un texto "buf" con un separador interno
' (Chr(30)); Obj/ArrJson lo convierten en JSON con sangría. Así no se
' dependen de arreglos ByRef (más portable entre Excel, WPS y otros motores).
Private Sub KV(ByRef buf As String, ByVal clave As String, ByVal valorJson As String)
    If buf <> "" Then buf = buf & Chr(30)
    buf = buf & """" & clave & """: " & valorJson
End Sub

Private Sub AgregarItem(ByRef buf As String, ByVal valorJson As String)
    If buf <> "" Then buf = buf & Chr(30)
    buf = buf & valorJson
End Sub

Private Function Obj(ByVal buf As String, ByVal nivel As Long) As String
    If buf = "" Then Obj = "{}": Exit Function
    Obj = "{" & vbCrLf & Sp(nivel + 1) & Replace(buf, Chr(30), "," & vbCrLf & Sp(nivel + 1)) & vbCrLf & Sp(nivel) & "}"
End Function

Private Function ArrJson(ByVal buf As String, ByVal nivel As Long) As String
    If buf = "" Then ArrJson = "[]": Exit Function
    ArrJson = "[" & vbCrLf & Sp(nivel + 1) & Replace(buf, Chr(30), "," & vbCrLf & Sp(nivel + 1)) & vbCrLf & Sp(nivel) & "]"
End Function

Private Function Sp(ByVal nivel As Long) As String
    Sp = Space(nivel * 2)
End Function

Private Function JStr(ByVal s As String) As String
    s = Trim(s)
    If s = "" Then JStr = "null" Else JStr = """" & EscJson(s) & """"
End Function

' Número JSON; si el texto no es numérico se escribe como texto; vacío = null.
Private Function JNum(ByVal v As Variant) As String
    Dim x As Variant
    If IsEmpty(v) Then JNum = "null": Exit Function
    If VarType(v) = vbString Then
        x = NumONada(CStr(v))
        If IsEmpty(x) Then JNum = JStr(CStr(v)): Exit Function
    Else
        x = v
    End If
    JNum = NumTxt(CDbl(x))
End Function

Private Function EscJson(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String, out() As String, escUni As Boolean
    escUni = Not SiCfg("JSON_UTF8")
    ReDim out(1 To Len(s))
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        c = AscW(ch)
        If c < 0 Then c = c + 65536
        Select Case c
            Case 34: out(i) = "\"""
            Case 92: out(i) = "\\"
            Case 8: out(i) = "\b"
            Case 9: out(i) = "\t"
            Case 10: out(i) = "\n"
            Case 12: out(i) = "\f"
            Case 13: out(i) = "\r"
            Case 160: out(i) = " "
            Case Is < 32: out(i) = "\u" & Right("000" & Hex(c), 4)
            Case Is > 126
                If escUni Then out(i) = "\u" & Right("000" & LCase(Hex(c)), 4) Else out(i) = ch
            Case Else: out(i) = ch
        End Select
    Next i
    EscJson = Join(out, "")
End Function

' Guarda en UTF-8 sin BOM con los servicios de LibreOffice.
Private Sub GuardarTexto(ByVal ruta As String, ByVal texto As String)
    Dim sfa As Object, salida As Object, tos As Object, url As String
    url = ConvertToURL(ruta)
    Set sfa = CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
    If sfa.exists(url) Then sfa.kill(url)
    Set salida = sfa.openFileWrite(url)
    Set tos = CreateUnoService("com.sun.star.io.TextOutputStream")
    tos.setOutputStream(salida)
    tos.setEncoding("UTF-8")
    tos.writeString(texto)
    tos.closeOutput()
End Sub



'==============================================================================
'  ARCHIVOS, CARPETAS Y NOMBRES
'==============================================================================
Private Function CrearCarpeta(ByVal ruta As String) As Boolean
    Dim partes() As String, i As Long, acum As String
    If CarpetaExiste(ruta) Then CrearCarpeta = True: Exit Function
    partes = Split(ruta, mSep)
    For i = LBound(partes) To UBound(partes)
        If i = LBound(partes) Then acum = partes(i) Else acum = acum & mSep & partes(i)
        If acum <> "" And Right(acum, 1) <> ":" Then
            If Not CarpetaExiste(acum) Then
                On Error Resume Next
                MkDir acum
                On Error GoTo 0
            End If
        End If
    Next i
    CrearCarpeta = CarpetaExiste(ruta)
End Function

Private Function CarpetaExiste(ByVal ruta As String) As Boolean
    On Error Resume Next
    CarpetaExiste = ((GetAttr(ruta) And vbDirectory) = vbDirectory)
End Function

Private Function CarpetaDe(ByVal ruta As String) As String
    Dim p As Long
    p = InStrRev(ruta, mSep)
    If p = 0 Then p = InStrRev(ruta, "/")
    If p > 0 Then CarpetaDe = Left(ruta, p - 1) Else CarpetaDe = CurDir()
End Function

' Quita caracteres no permitidos en nombres de archivo/carpeta de Windows.
Private Function NombreSeguro(ByVal s As String) As String
    Dim malos As Variant, i As Long
    malos = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab, vbCr, vbLf)
    For i = LBound(malos) To UBound(malos)
        s = Replace(s, malos(i), "_")
    Next i
    s = Trim(s)
    Do While Len(s) > 0 And (Right(s, 1) = "." Or Right(s, 1) = " ")
        s = Left(s, Len(s) - 1)
    Loop
    If s = "" Then s = "SIN_NOMBRE"
    NombreSeguro = Left(s, 120)
End Function

' Nombre de hoja válido (máx. 31, sin []:*?/\) y único dentro del libro.
Private Function NombreHojaUnico(ByVal s As String, ByVal usadas As Collection) As String
    Dim malos As Variant, i As Long, nomBase As String, cand As String, n As Long, existe As Boolean
    malos = Array("[", "]", ":", "*", "?", "/", "\")
    For i = LBound(malos) To UBound(malos)
        s = Replace(s, malos(i), " ")
    Next i
    s = Trim(s)
    Do While Left(s, 1) = Chr(39)
        s = Mid(s, 2)
    Loop
    Do While Right(s, 1) = Chr(39)
        s = Left(s, Len(s) - 1)
    Loop
    If s = "" Then s = "SEDE"
    nomBase = Left(s, 31)
    cand = nomBase
    n = 1
    Do
        existe = False
        On Error Resume Next
        existe = (usadas.Item(UCase(cand)) <> "")
        On Error GoTo 0
        If Not existe Then Exit Do
        n = n + 1
        cand = Left(nomBase, 31 - Len(" (" & n & ")")) & " (" & n & ")"
    Loop
    NombreHojaUnico = cand
End Function

'==============================================================================
'  CONFIGURACIÓN (hojas CONFIG y SEDES)
'==============================================================================
Private Function Cfg(ByVal clave As String, ByVal porDefecto As String) As String
    Dim v As String
    ' Los valores se guardan con prefijo "=" para distinguir "vacío" de "no existe"
    On Error Resume Next
    v = mCfg.Item(UCase(clave))
    On Error GoTo 0
    If v = "" Then Cfg = porDefecto Else Cfg = Mid(v, 2)
End Function

Private Function SiCfg(ByVal clave As String) As Boolean
    Dim v As String
    v = UCase(Cfg(clave, "SI"))
    SiCfg = (v = "SI" Or v = "S" Or v = "1" Or v = "TRUE" Or v = "VERDADERO")
End Function

Private Sub CargarConfig()
    Dim ws As Worksheet, r As Long, k As String
    Set mCfg = New Collection
    Set ws = ThisWorkbook.Worksheets(HOJA_CONFIG)
    For r = 2 To UltimaFila(ws)
        k = UCase(Trim(ValorATexto(ws.Cells(r, 1).Value)))
        If k <> "" Then
            If Not ExisteClave(mCfg, k) Then mCfg.Add "=" & Trim(ValorATexto(ws.Cells(r, 2).Value)), k
        End If
    Next r
End Sub

Private Sub CargarSedes()
    Dim ws As Worksheet, r As Long, uf As String, sede As String, hoja As String
    Set mSedes = New Collection
    Set mHojas = New Collection
    Set ws = ThisWorkbook.Worksheets(HOJA_SEDES)
    For r = 2 To UltimaFila(ws)
        uf = Norm(ValorATexto(ws.Cells(r, 1).Value))
        sede = Trim(ValorATexto(ws.Cells(r, 2).Value))
        hoja = Trim(ValorATexto(ws.Cells(r, 3).Value))
        If uf <> "" And sede <> "" Then
            If Not ExisteClave(mSedes, uf) Then mSedes.Add sede, uf
            If hoja <> "" Then
                If Not ExisteClave(mHojas, Norm(sede)) Then mHojas.Add hoja, Norm(sede)
            End If
        End If
    Next r
End Sub

' Valores por defecto de CONFIG: "CLAVE|VALOR|DESCRIPCIÓN" (agregue líneas aquí).
Private Function DefaultsConfig() As Collection
    Dim d As Collection
    Set d = New Collection
    d.Add "NIT_OBLIGADO|901433283|NIT del facturador (numDocumentoIdObligado), sin dígito de verificación"
    d.Add "COD_PRESTADOR|660001850101|Código de habilitación REPS de 12 dígitos (codPrestador)"
    d.Add "COD_PAIS_RESIDENCIA|170|Si la entrada no trae la columna codPaisResidencia"
    d.Add "COD_MUNICIPIO_RESIDENCIA|63001|Código DIVIPOLA por defecto"
    d.Add "COD_ZONA_RESIDENCIA|02|01 rural, 02 urbano"
    d.Add "INCAPACIDAD|NO|SI / NO"
    d.Add "COD_PAIS_ORIGEN|170|Código país de origen"
    d.Add "CONCEPTO_RECAUDO|05|01 copago, 02 cuota moderadora, 03 pagos compartidos, 04 anticipo, 05 no aplica"
    d.Add "VALOR_PAGO_MODERADOR|0|Valor pago moderador"
    d.Add "VALOR_DISPENSACION|0|vrDispensacion"
    d.Add "TIPO_MEDICAMENTO|01|01 PBS, 02 no PBS/MIPRES, 03 vital no disponible, 04 preparación magistral, 05 UNIRS..."
    d.Add "TIPO_OS|01|tipoOS: 01 dispositivos/insumos, 02 traslados, 03 estancias, 04 servicios complementarios"
    d.Add "TIPO_DOC_PROFESIONAL|CC|Tipo de documento del profesional que ordena"
    d.Add "DOC_PROFESIONAL_DEFECTO||Si se deja vacío y la entrada no trae Cedula Medico, queda null"
    d.Add "DIAGNOSTICO_DEFECTO||CIE-10 por defecto si la entrada no trae CODIGODXI (obligatorio en medicamentos)"
    d.Add "DIAS_TRATAMIENTO_DEFECTO||diasTratamiento por defecto (obligatorio en medicamentos)"
    d.Add "UNIDAD_MIN_DISPENSA_DEFECTO||unidadMinDispensa por defecto"
    d.Add "PALABRAS_CAPITA|CAPITA,CÁPITA|Solo si el contrato no tiene regla en MODALIDADES: CÁPITA si el contrato contiene alguna"
    d.Add "TIPOS_CONTRIBUTIVO|01,02,03|tipoUsuario que se clasifican como contributivo"
    d.Add "TIPOS_SUBSIDIADO|04|tipoUsuario que se clasifican como subsidiado"
    d.Add "TIPOS_ESPECIAL|06,07|tipoUsuario de régimen especial o de excepción (p. ej. magisterio) -> carpeta ESPECIAL"
    d.Add "GENERAR_CONSOLIDADO|SI|Archivo CONSOLIDADO con una hoja por sede (columnas en la hoja COLUMNAS)"
    d.Add "GENERAR_AUDITORIA|SI|Archivo para AUDITORES con una hoja por sede (columnas en la hoja COLUMNAS)"
    d.Add "GENERAR_EXCEL_FACTURA|SI|Excel dentro de cada carpeta de factura"
    d.Add "NOMBRE_CONSOLIDADO|CONSOLIDADO|Nombre base del archivo consolidado (se le agrega el rango de fechas)"
    d.Add "NOMBRE_AUDITORIA|AUDITORIA|Nombre base del archivo para auditores"
    d.Add "CARPETA_POR_EMPRESA|NO|SI = SALIDA\EMPRESA\FACTURA en lugar de SALIDA\FACTURA"
    d.Add "MEDICAMENTOS_CON_CUM_EN|medicamentos|medicamentos  u  otrosServicios (como la plantilla SANITAS)"
    d.Add "FORMATO_FECHA_ENTRADA|MDY|Solo para fechas en texto: MDY (12/5/2026 = 5 dic) o DMY"
    d.Add "FORMATO_FECHA_EXCEL|m/d/yyyy|Formato de la columna FECHA/HORA del Excel por sede"
    d.Add "FACTURA_VACIA|SIN_FACTURA|Carpeta para filas sin número de factura. Escriba OMITIR para saltarlas"
    d.Add "CARPETA_SALIDA||Vacío = carpeta nueva junto al archivo de entrada"
    d.Add "HOJA_ENTRADA||Vacío = primera hoja del archivo de entrada"
    d.Add "JSON_UTF8|SI|SI = UTF-8 sin BOM. NO = ASCII con tildes escapadas \uXXXX"
    d.Add "INCLUIR_CAMPOS_CIE11|SI|Campos CIE-11 de la plantilla 0948"
    d.Add "INCLUIR_CODIGO_VIDA|SI|Campo codigoVIDA de la plantilla 0948"
    d.Add "INCLUIR_REGISTRO_SIRAS|SI|Campo registroSIRAS en usuarios"
    d.Add "INCLUIR_NUMAUTORIZACION_MEDICAMENTOS|NO|Res. 2275 lo incluye; la plantilla 0948 no"
    Set DefaultsConfig = d
End Function

Private Sub CrearHojaConfig()
    Dim ws As Worksheet, d As Collection, it As Variant, p() As String, r As Long, existe As Boolean, k As Long, ultima As Long
    Set ws = ObtenerHoja(HOJA_CONFIG)
    If Trim(ValorATexto(ws.Cells(1, 1).Value)) = "" Then
        ws.Range("A1:C1").Value = Array("CLAVE", "VALOR", "DESCRIPCIÓN")
        ws.Range("A1:C1").Font.Bold = True
        ws.Columns(2).NumberFormat = "@"
    End If
    Set d = DefaultsConfig()
    For Each it In d
        p = Split(CStr(it), "|")
        existe = False
        ultima = UltimaFila(ws)
        For k = 2 To ultima
            If UCase(Trim(ValorATexto(ws.Cells(k, 1).Value))) = p(0) Then existe = True: Exit For
        Next k
        If Not existe Then
            r = ultima + 1
            ws.Cells(r, 1).Value = p(0)
            ws.Cells(r, 2).NumberFormat = "@"
            ws.Cells(r, 2).Value = p(1)
            ws.Cells(r, 3).Value = p(2)
        End If
    Next it
End Sub

Private Sub CrearHojaSedes()
    Dim ws As Worksheet
    Set ws = ObtenerHoja(HOJA_SEDES)
    If Trim(ValorATexto(ws.Cells(1, 1).Value)) = "" Then
        ws.Range("A1:C1").Value = Array("UNIDAD FUNCIONAL", "SEDE", "NOMBRE HOJA (opcional, máx. 31)")
        ws.Range("A1:C1").Font.Bold = True
        ws.Range("A2:C2").Value = Array("DISPENSACION MEIDE", "DISTRIBUCION DE MEDICAMENTOS DISTRIMEDV S.A.S (MEIDE)", "MEIDE")
    End If
End Sub

Private Function ObtenerHoja(ByVal nombre As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nombre)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nombre
    End If
    Set ObtenerHoja = ws
End Function



'==============================================================================
'  REGISTRO (LOG) Y RESUMEN
'==============================================================================
Private Sub Registrar(ByVal nivel As String, ByVal fac As String, ByVal filaDatos As Long, ByVal msg As String)
    Dim filaReal As Variant
    If filaDatos > 0 Then filaReal = filaDatos + mOffsetFila Else filaReal = ""
    mLog.Add nivel & SEP_LOG & fac & SEP_LOG & filaReal & SEP_LOG & Replace(msg, SEP_LOG, " ")
    If nivel = "ERROR" Then
        nErr = nErr + 1
    ElseIf nivel = "AVISO" Then
        nAdv = nAdv + 1
    End If
End Sub

Private Sub RegistrarUnico(ByVal nivel As String, ByVal fac As String, ByVal filaDatos As Long, ByVal msg As String)
    If ExisteClave(mLogUnico, msg) Then Exit Sub        ' ya registrado
    mLogUnico.Add "1", msg
    Registrar nivel, fac, filaDatos, msg
End Sub

Private Function TextoResumen(ByVal raiz As String, ByVal seg As Double) As String
    Dim s As String
    s = "Tiempo: " & Format(seg, "0.0") & " s" & vbCrLf & _
        "Filas procesadas: " & nFilasOk & "   |   Filas omitidas: " & nFilasOmit & vbCrLf & _
        "Carpetas de factura creadas: " & nCarpetas & vbCrLf & _
        "Consolidado por sede: " & nConsol & "   |   Archivo auditores por sede: " & nAudit & vbCrLf & _
        "Excel por factura: " & nExcel & vbCrLf & _
        "Archivos FEV-RIPS (JSON): " & (nJsonCapita + nJsonContrib + nJsonSubs + nJsonEsp + nJsonSinReg) & vbCrLf & _
        "   - Cápita: " & nJsonCapita & vbCrLf & _
        "   - Evento contributivo: " & nJsonContrib & vbCrLf & _
        "   - Evento subsidiado: " & nJsonSubs & vbCrLf & _
        "   - Evento especial: " & nJsonEsp & vbCrLf & _
        "   - Evento sin régimen: " & nJsonSinReg & vbCrLf & _
        "Avisos: " & nAdv & "   |   Errores: " & nErr & "  (ver hoja LOG)" & vbCrLf & _
        "Carpeta de salida: " & raiz
    TextoResumen = s
End Function

Private Sub EscribirLog(ByVal raiz As String, ByVal rutaEntrada As String, ByVal seg As Double)
    Dim ws As Worksheet, i As Long, datos() As Variant, f As Integer, lineas() As String, res As String, linea As Variant, txt As String
    On Error Resume Next
    res = TextoResumen(raiz, seg)
    Set ws = ObtenerHoja(HOJA_LOG)
    ws.Cells.Clear
    ws.Range("A1").Value = "RESUMEN DEL PROCESO  " & FmtFH(Now) & "  -  " & rutaEntrada
    ws.Range("A1").Font.Bold = True
    lineas = Split(res, vbCrLf)
    For i = LBound(lineas) To UBound(lineas)
        ws.Cells(2 + i, 1).Value = lineas(i)
    Next i
    ws.Range("A18:D18").Value = Array("NIVEL", "FACTURA", "FILA ORIGEN", "MENSAJE")
    ws.Range("A18:D18").Font.Bold = True
    If mLog.Count > 0 Then
        ReDim datos(1 To mLog.Count, 1 To 4)
        For i = 1 To mLog.Count
            linea = Split(mLog.Item(i), SEP_LOG)
            datos(i, 1) = linea(0): datos(i, 2) = linea(1)
            datos(i, 3) = linea(2): datos(i, 4) = linea(3)
        Next i
        ws.Range(ws.Cells(19, 1), ws.Cells(18 + mLog.Count, 4)).Value = datos
    End If
    ws.Columns("A:C").AutoFit

    ' Copia en texto dentro de la carpeta de salida
    If raiz <> "" And CarpetaExiste(raiz) Then
        txt = "RESUMEN DEL PROCESO  " & FmtFH(Now) & vbCrLf & "Entrada: " & rutaEntrada & vbCrLf & res & vbCrLf & vbCrLf & _
              "NIVEL" & vbTab & "FACTURA" & vbTab & "FILA" & vbTab & "MENSAJE" & vbCrLf
        For i = 1 To mLog.Count
            linea = Split(mLog.Item(i), SEP_LOG)
            txt = txt & linea(0) & vbTab & linea(1) & vbTab & linea(2) & vbTab & linea(3) & vbCrLf
        Next i
        GuardarTexto raiz & mSep & "LOG_PROCESO.txt", txt
    End If
End Sub

Private Sub MostrarResumen(ByVal raiz As String, ByVal seg As Double)
    Dim resp As Long
    If mSilencioso Then Exit Sub
    If nCarpetas = 0 Then
        MsgBox "No se generaron archivos." & vbCrLf & vbCrLf & TextoResumen(raiz, seg) & vbCrLf & vbCrLf & _
               "Revise la hoja LOG.", vbExclamation, "FEV-RIPS"
        ThisWorkbook.Worksheets(HOJA_LOG).Activate
        Exit Sub
    End If
    resp = MsgBox("Proceso terminado." & vbCrLf & vbCrLf & TextoResumen(raiz, seg) & vbCrLf & vbCrLf & _
                  "¿Abrir la carpeta de salida?", vbInformation + vbYesNo, "FEV-RIPS")
    If resp = vbYes Then
        On Error Resume Next
        Dim sh As Object
        Set sh = CreateUnoService("com.sun.star.system.SystemShellExecute")
        sh.execute(ConvertToURL(raiz), "", 0)
    End If
End Sub

'==============================================================================
'  UTILIDADES
'==============================================================================
' Última fila usada de la hoja (UsedRange: igual en Excel y WPS).
Private Function UltimaFila(ByVal ws As Worksheet) As Long
    With ws.UsedRange
        UltimaFila = .Row + .Rows.Count - 1
    End With
End Function

' Verdadero si la colección (de textos no vacíos) tiene la clave.
Private Function ExisteClave(ByVal col As Collection, ByVal clave As String) As Boolean
    Dim v As String
    On Error Resume Next
    v = CStr(col.Item(clave))
    On Error GoTo 0
    ExisteClave = (v <> "")
End Function
' Normaliza texto: minúsculas, sin tildes, solo letras y números.
Private Function Norm(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    s = LCase(s)
    s = Replace(s, ChrW(225), "a"): s = Replace(s, ChrW(233), "e"): s = Replace(s, ChrW(237), "i")
    s = Replace(s, ChrW(243), "o"): s = Replace(s, ChrW(250), "u"): s = Replace(s, ChrW(252), "u")
    s = Replace(s, ChrW(241), "n")
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then out = out & ch
    Next i
    Norm = out
End Function

Private Function EnLista(ByVal valor As String, ByVal lista As String) As Boolean
    Dim p() As String, i As Long
    If valor = "" Then Exit Function
    p = Split(lista, ",")
    For i = LBound(p) To UBound(p)
        If Trim(p(i)) = valor Then EnLista = True: Exit Function
    Next i
End Function
