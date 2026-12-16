function main(workbook: ExcelScript.Workbook) {
    const destino = workbook.getWorksheet("Programa2026");
    const empleados = workbook.getWorksheet("Empleados");

    if (!destino || !empleados) {
        throw new Error("Verifica las hojas Programa2026 y Empleados.");
    }

    function mezclar<T>(lista: T[]): T[] {
        const r = [...lista];

        for (let i = r.length - 1; i > 0; i--) {
            const j = Math.floor(Math.random() * (i + 1));
            [r[i], r[j]] = [r[j], r[i]];
        }

        return r;
    }

    function leerLista(
        columna: number,
        min: number,
        max: number
    ): string[] {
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

    function crearMatriz(
        filas: number,
        columnas: number
    ): string[][] {
        return Array.from(
            { length: filas },
            () => Array<string>(columnas).fill("")
        );
    }

    function colocarEnColumna(
        matriz: string[][],
        columna: number,
        nombres: string[]
    ): void {
        if (nombres.length > matriz.length) {
            throw new Error(
                `Hay ${nombres.length} asignaciones para solo ` +
                `${matriz.length} filas disponibles en la columna ${columna + 1}.`
            );
        }

        const filas = mezclar(
            Array.from({ length: matriz.length }, (_, i) => i)
        ).slice(0, nombres.length);

        const asignados = mezclar(nombres);

        for (let i = 0; i < asignados.length; i++) {
            matriz[filas[i]][columna] = asignados[i];
        }
    }

    const listaA = leerLista(0, 10, 40);
    const listaB = leerLista(1, 2, 5);
    const listaC = leerLista(2, 2, 4);
    const listaD = leerLista(3, 3, 7);
    const listaE = leerLista(4, 1, 10);

    const r1 = crearMatriz(55, 4);
    const r2 = crearMatriz(24, 4);
    const r3 = crearMatriz(8, 4);
    const r4 = crearMatriz(7, 4);
    const r5 = crearMatriz(12, 4);

    for (let col = 0; col < 4; col++) {
        colocarEnColumna(r1, col, mezclar(listaA));
    }

    for (let col = 0; col < 4; col++) {
        colocarEnColumna(r5, col, mezclar(listaE));
    }

    for (let col = 0; col < 4; col++) {
        colocarEnColumna(r2, col, [...listaB, ...listaB]);
    }

    for (let col = 0; col < 4; col++) {
        colocarEnColumna(r3, col, [...listaC, ...listaC]);
    }

    const nombresEspeciales: string[] = [listaD[0]];

    for (let i = 1; i < listaD.length; i++) {
        nombresEspeciales.push(listaD[i]);
        nombresEspeciales.push(listaD[i]);
    }

    const filasEspeciales = r4.length;
    const columnasEspeciales = r4[0].length;

    if (
        nombresEspeciales.length >
        filasEspeciales * columnasEspeciales
    ) {
        throw new Error(
            "No hay suficientes celdas en M114:P120 para las asignaciones."
        );
    }

    for (const nombre of mezclar(nombresEspeciales)) {
        const columnasDisponibles: number[] = [];

        for (let col = 0; col < columnasEspeciales; col++) {
            let yaExiste = false;
            let hayEspacio = false;

            for (let fila = 0; fila < filasEspeciales; fila++) {
                if (r4[fila][col] === nombre) {
                    yaExiste = true;
                }

                if (r4[fila][col] === "") {
                    hayEspacio = true;
                }
            }

            if (!yaExiste && hayEspacio) {
                columnasDisponibles.push(col);
            }
        }

        if (columnasDisponibles.length === 0) {
            throw new Error(
                `No se pudo distribuir "${nombre}" sin repetirlo ` +
                "en una misma columna del rango especial."
            );
        }

        const colElegida = columnasDisponibles[
            Math.floor(Math.random() * columnasDisponibles.length)
        ];

        const filasDisponibles: number[] = [];

        for (let fila = 0; fila < filasEspeciales; fila++) {
            if (r4[fila][colElegida] === "") {
                filasDisponibles.push(fila);
            }
        }

        const filaElegida = filasDisponibles[
            Math.floor(Math.random() * filasDisponibles.length)
        ];

        r4[filaElegida][colElegida] = nombre;
    }

    destino.getRange("M6:P60").setValues(r1);
    destino.getRange("M68:P91").setValues(r2);
    destino.getRange("M99:P106").setValues(r3);
    destino.getRange("M114:P120").setValues(r4);
    destino.getRange("M128:P139").setValues(r5);
}

