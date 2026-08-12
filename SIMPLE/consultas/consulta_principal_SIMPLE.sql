        SELECT
            esp.`Fecha de creación`,
            esp.`Orden de trabajo`,
            esp.`OT WFM`,
            esp.Descripción,
            esp.`Tipo de trabajo`,
            esp.`Ciudad / Municipio`,
            esp.Aliado,
            UCASE(esp.Prioridad) AS Prioridad,
            UCASE(fa.familia) AS Tipo,
            esp.`Articulo de configuración`,
            esp.Estado,
            UCASE(IF(om.Segmento IS NULL, "VALIDAR SEGMENTO", om.Segmento)) AS Segmento
        FROM
            ccot.espejo esp
        LEFT JOIN
            ccot.familias fa
        ON
            esp.`Ruta de clasificación` = fa.`clasificación`
        LEFT JOIN
            ccot.`clasificacion_o&m` om
        ON
            esp.`Ruta de clasificación` = om.Clasificacion ;