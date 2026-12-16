function main(workbook: ExcelScript.Workbook) {
    const destino = workbook.getWorksheet("Programa2027");
    const empleados = workbook.getWorksheet("Empleados");

    if (!destino || !empleados) {
        throw new Error("Verifica las hojas Programado2027 y Empleados.");
    }

    function mezclar<T>(lista: T[]): T[] {
        const r = [...lista];
        for (let i = r.length - 1; i > 0; i--) {
            const j = Math.floor(Math.random() * (i + 1));
            [r[i], r[j]] = [r[j], r[i]];
        }
        return r;
    }

    function leerLista(columna: number, min: number, max: number): string[] {
        const datos = empleados
            .getRangeByIndexes(1, columna, 499, 1)
            .getValues();

        const lista: string[] = [];
        const vistos = new Set<string>();

        for (const fila of datos) {
            const nombre = String(fila[0] ?? "").trim();
            const clave = nombre.toLocaleLowerCase();

            if (nombre && !vistos.has(clave)) {
                lista.push(nombre);
                vistos.add(clave);
            }
        }

        if (lista.length < min || lista.length > max) {
            throw new Error(
                `La columna ${columna + 1} de Empleados debe tener entre ` +
                `${min} y ${max} nombres únicos. Encontrados: ${lista.length}.`
            );
        }

        return lista;
    }

    function crearMatriz(filas: number, columnas: number): string[][] {
        return Array.from(
            { length: filas },
            () => Array<string>(columnas).fill("")
        );
    }

    function colocarEnColumna(
        matriz: string[][],
        columna: number,
        nombres: string[]
    ) {
        if (nombres.length > matriz.length) {
            throw new Error("Hay más asignaciones que filas disponibles.");
        }

        const filas = mezclar(
            Array.from({ length: matriz.length }, (_, i) => i)
        ).slice(0, nombres.length);

        const asignados = mezclar(nombres);

        for (let i = 0; i < asignados.length; i++) {
            matriz[filas[i]][columna] = asignados[i];
        }
    }

    function colocarEnTodoElRango(
        matriz: string[][],
        nombres: string[]
    ) {
        const filas = matriz.length;
        const columnas = matriz[0].length;
        const posiciones = mezclar(
            Array.from({ length: filas * columnas }, (_, i) => i)
        ).slice(0, nombres.length);

        const asignados = mezclar(nombres);

        for (let i = 0; i < asignados.length; i++) {
            const posicion = posiciones[i];
            matriz[Math.floor(posicion / columnas)][posicion % columnas] =
                asignados[i];
        }
    }

    const listaA = leerLista(0, 10, 20);
    const listaB = leerLista(1, 2, 5);
    const listaC = leerLista(2, 2, 5);
    const listaD = leerLista(3, 3, 7);

    const r1 = crearMatriz(14, 4);
    const r2 = crearMatriz(18, 4);
    const r3 = crearMatriz(14, 4);
    const r4 = crearMatriz(5, 4);
    const r5 = crearMatriz(18, 4);

    for (let col = 0; col < 4; col++) {
        const nombres = mezclar(listaA);
        const cantidadPrimero = Math.ceil(nombres.length / 2);

        colocarEnColumna(r1, col, nombres.slice(0, cantidadPrimero));
        colocarEnColumna(r5, col, nombres.slice(cantidadPrimero));
    }

    for (let col = 0; col < 4; col++) {
        colocarEnColumna(r2, col, [...listaB, ...listaB]);
    }

    for (let col = 0; col < 4; col++) {
        colocarEnColumna(r3, col, [...listaC, ...listaC]);
    }

    const rangoEspecial = destino.getRange("B103:E107");
    const salidaEspecial: string[][] = Array.from(
        { length: 5 },
        () => Array<string>(4).fill("")
    );

    const nombresEspeciales: string[] = [];
    nombresEspeciales.push(listaD[0]);

    for (let i = 1; i < listaD.length; i++) {
        nombresEspeciales.push(listaD[i]);
        nombresEspeciales.push(listaD[i]);
    }

    if (nombresEspeciales.length > 20) {
        throw new Error(
            "No hay suficientes celdas en B103:E107 para las asignaciones."
        );
    }

    for (let i = 0; i < nombresEspeciales.length; i++) {
        const nombre = nombresEspeciales[i];

        const columnasDisponibles: number[] = [];

        for (let col = 0; col < 4; col++) {
            let yaExiste = false;

            for (let fila = 0; fila < 5; fila++) {
                if (salidaEspecial[fila][col] === nombre) {
                    yaExiste = true;
                    break;
                }
            }

            if (!yaExiste) {
                columnasDisponibles.push(col);
            }
        }

        if (columnasDisponibles.length === 0) {
            throw new Error(
                `No se pudo distribuir "${nombre}" sin repetirlo en una columna.`
            );
        }

        const colElegida = columnasDisponibles[
            Math.floor(Math.random() * columnasDisponibles.length)
        ];

        const filasDisponibles: number[] = [];

        for (let fila = 0; fila < 5; fila++) {
            if (salidaEspecial[fila][colElegida] === "") {
                filasDisponibles.push(fila);
            }
        }

        if (filasDisponibles.length === 0) {
            throw new Error(
                `No hay espacio disponible para "${nombre}" en la columna elegida.`
            );
        }

        const filaElegida = filasDisponibles[
            Math.floor(Math.random() * filasDisponibles.length)
        ];

        salidaEspecial[filaElegida][colElegida] = nombre;
    }

    destino.getRange("B6:E19").setValues(r1);
    destino.getRange("B42:E59").setValues(r2);
    destino.getRange("B67:E80").setValues(r3);
    destino.getRange("B103:E107").setValues(salidaEspecial);
    destino.getRange("B114:E131").setValues(r5);
}
