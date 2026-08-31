const excelFileInput = document.getElementById('excelFile');
const generarBtn = document.getElementById('generarBtn');
const statusDiv = document.getElementById('status');

let datosExcel = [];

// 1. Leer el archivo Excel cuando el usuario lo selecciona
excelFileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    statusDiv.innerHTML = "Leyendo archivo Excel...";
    
    const reader = new FileReader();
    reader.onload = (event) => {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        // Coger la primera pestaña del Excel
        const primeraHoja = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[primeraHoja];
        
        // Convertir los datos a formato JSON
        datosExcel = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
        
        if (datosExcel.length > 0) {
            generarBtn.disabled = false;
            statusDiv.innerHTML = `✅ Excel cargado. Se han detectado ${datosExcel.length} filas para procesar.`;
        } else {
            statusDiv.innerHTML = "❌ El archivo Excel parece estar vacío o no tiene el formato correcto.";
        }
    };
    reader.readAsArrayBuffer(file);
});

// 2. Generar los PDFs cuando se pulsa el botón
generarBtn.addEventListener('click', async () => {
    if (datosExcel.length === 0) return;
    
    generarBtn.disabled = true;
    statusDiv.innerHTML = "Cargando plantilla F15-Entrega de material.pdf...";

    try {
        // Cargar el PDF vacío desde la carpeta de GitHub
        const urlPlantilla = './plantillas/F15-Entrega de material.pdf';
        const response = await fetch(urlPlantilla);
        if (!response.ok) throw new Error("No se encontró la plantilla en ./plantillas/F15-Entrega de material.pdf");
        const arrayBuffer = await response.arrayBuffer();

        // Inicializar el creador de archivos ZIP
        const zip = new JSZip();
        
        // Preparar fechas
        const hoy = new Date();
        const yyyy = hoy.getFullYear();
        const mm = String(hoy.getMonth() + 1).padStart(2, '0');
        const dd = String(hoy.getDate()).padStart(2, '0');
        const fechaFormatoPDF = `${dd}/${mm}/${yyyy}`;
        const fechaFormatoArchivo = `${yyyy}${mm}${dd}`;

        statusDiv.innerHTML = "Rellenando PDFs. Por favor, espera...";

        // 3. Procesar cada fila del Excel
        for (let i = 0; i < datosExcel.length; i++) {
            const fila = datosExcel[i];
            
            // Adaptamos los nombres de las columnas a como suelen venir del Excel (en mayúsculas)
            const peticion = fila['PETICIÓN'] || fila['PETICION'] || '';
            const nombre = fila['NOMBRE USUARIO'] || '';
            const apellidos = fila['APELLIDOS USUARIO'] || '';
            const modeloEquipo = fila['MODELO EQUIPO'] || '';
            const numEquipo = fila['Nº EQUIPO'] || fila['N° EQUIPO'] || 'SinEquipo';
            const numSerie = fila['Nº SERIE'] || fila['N° SERIE EQUIPO'] || '';
            const perifericos = fila['PERIFÉRICOS ADICIONALES'] || fila['PERIFERICOS ADICIONALES'] || '';
            const tipoSoporte = (fila['TIPO SOPORTE'] || '').toString().toUpperCase().trim();

            // Clonar la plantilla PDF para esta fila
            const pdfDoc = await PDFLib.PDFDocument.load(arrayBuffer);
            const form = pdfDoc.getForm();

            // Rellenar campos de texto (silenciamos errores si algún campo no existe)
            try {
                form.getTextField('Nombre').setText(nombre.toString());
                form.getTextField('Apellidos').setText(apellidos.toString());
                form.getTextField('FechaRecibo').setText(fechaFormatoPDF);
                form.getTextField('MarcaModelo').setText(modeloEquipo.toString());
                form.getTextField('NumEquipo').setText(numEquipo.toString());
                form.getTextField('NumSerie').setText(numSerie.toString());
                form.getTextField('Observaciones').setText(peticion.toString());
                form.getTextField('Componentes').setText(perifericos.toString());
            } catch (err) { /* Ignorar errores de campos faltantes */ }

            // Rellenar Checkboxes
            let nombreCheckboxPDF = '';
            if (tipoSoporte === 'PC') nombreCheckboxPDF = 'Check_PC';
            else if (tipoSoporte === 'PORTATIL' || tipoSoporte === 'PORTÁTIL') nombreCheckboxPDF = 'Check_PORTATIL';
            else if (tipoSoporte === 'WORKSTATION') nombreCheckboxPDF = 'Check_WORKSTATION';
            else if (tipoSoporte === 'PROYECTOR') nombreCheckboxPDF = 'Check_PROYECTOR';
            else if (tipoSoporte === 'CAMARA' || tipoSoporte === 'CÁMARA') nombreCheckboxPDF = 'Check_CAMARA';
            else if (tipoSoporte === 'OTRO') nombreCheckboxPDF = 'Check_OTRO';

            if (nombreCheckboxPDF) {
                try {
                    form.getCheckBox(nombreCheckboxPDF).check();
                } catch (err) { /* Ignorar errores de checkboxes faltantes */ }
            }

            // Guardar este PDF generado y meterlo en el ZIP
            const pdfBytes = await pdfDoc.save();
            const nombreArchivoPDF = `F15-${numEquipo}-${fechaFormatoArchivo}.pdf`;
            
            // Añadimos el archivo a la carpeta virtual del ZIP
            zip.file(nombreArchivoPDF, pdfBytes);
        }

        statusDiv.innerHTML = "Comprimiendo archivo ZIP...";
        
        // 4. Generar y descargar el archivo ZIP final
        const zipContent = await zip.generateAsync({type: "blob"});
        saveAs(zipContent, `Entregas_IT_${fechaFormatoArchivo}.zip`);

        statusDiv.innerHTML = "🎉 ¡Proceso completado con éxito! Revisa tus descargas.";
        
    } catch (error) {
        console.error(error);
        statusDiv.innerHTML = `<span style="color:red">❌ Error: ${error.message}</span>`;
    } finally {
        generarBtn.disabled = false;
    }
});