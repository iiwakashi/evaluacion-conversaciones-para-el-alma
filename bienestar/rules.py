"""Reglas de la evaluación: hoja, columnas obligatorias e indicadores.

Antes venían en la hoja SET UP de cada Excel. Los textos de las respuestas deben
quedar iguales a los del formulario, porque con ellos se asigna el color.
"""

from __future__ import annotations


SHEET_NAME = "Sheet1"
ID_COLUMN = "Número de documento"
NAME_COLUMN = "Nombre2"
TERRITORY_COLUMN = "Ciudad"

# Columnas predeterminadas del formulario: ninguna puede faltar; las adicionales se ignoran.
REQUIRED_COLUMNS = (
    "ID",
    "Hora de inicio",
    "Hora de finalización",
    "Correo electrónico",
    "Nombre",
    "Hora de la última modificación",
    "Número de documento",
    "Nombre2",
    "Ciudad",
    "Tiempo de bienestar personal: Por favor escoge la opción que más se ajuste a ti.",
    "Reflexión sobre las emociones propias: Por favor escoge la opción que más se ajuste a ti.",
    "Herramientas de autorregulación: Por favor escoge la opción que más se ajuste a ti.",
    "Dificultad para afrontar situaciones difíciles: Por favor escoge la opción que más se ajuste a ti.",
    "Red de amigos y Familiares: Por favor escoge la opción que más se ajuste a ti.",
    "Búsqueda de apoyo: Por favor escoge la opción que más se ajuste a ti:",
    "Establecimiento de limites: Por favor escoge la opción que más se ajuste a ti:",
    "Consulta a profesionales de la salud: Por favor escoge la opción que más se ajuste a ti",
)

# Respuestas: 1 = rojo, 2 = amarillo, 3 = verde.
INDICATOR_RULES = (
    {
        "number": "1",
        "dimension": "De si mismo",
        "label": "Tiempo de bienestar personal",
        "response_column": "Tiempo de bienestar personal: Por favor escoge la opción que más se ajuste a ti.",
        "answers": {
            1: "No tomo el tiempo para realizar actividades que me resultan relajantes o agradables.",
            2: "Una vez en el año me tomo el tiempo para realizar actividades que me resultan relajantes o agradables.",
            3: "Por lo menos una vez al mes me tomo el tiempo para realizar actividades que me resultan relajantes o agradables.",
        },
    },
    {
        "number": "2",
        "dimension": "De si mismo",
        "label": "Reflexión sobre las emociones propias",
        "response_column": "Reflexión sobre las emociones propias: Por favor escoge la opción que más se ajuste a ti.",
        "answers": {
            1: "No reflexiono sobre mí mismo(a); por tanto, me es difícil comprender mis emociones y necesidades.",
            2: "Creo que es importante reflexionar sobre mí mismo(a) para comprender mejor mis emociones y necesidades y pero casi nunca lo hago.",
            3: "Creo que es importante reflexionar sobre mí mismo(a) para comprender mis emociones y necesidades y además tomo el tiempo para hacerlo de manera frecuente.",
        },
    },
    {
        "number": "3",
        "dimension": "De si mismo",
        "label": "Herramientas de autorregulación",
        "response_column": "Herramientas de autorregulación: Por favor escoge la opción que más se ajuste a ti.",
        "answers": {
            1: "No sé cómo cambiar mi estado de ánimo cuando me siento estresado(a), angustiado(a) o desanimado(a).",
            2: "Reconozco que cuando estoy estresado(a), angustiado(a) o desanimado(a) debo hacer alguna práctica para cambiar mi estado de ánimo, pero no busco alguna o no la practico.",
            3: "Cuando estoy estresado(a), angustiado(a) o desanimada(a) se cómo puedo cambiar mi estado de ánimo y realizo prácticas como: la respiración profunda, conversar con alguien, caminar, meditar caminar u otras prácticas.",
        },
    },
    {
        "number": "4",
        "dimension": "De si mismo",
        "label": "Dificultad para afrontar situaciones difíciles",
        "response_column": "Dificultad para afrontar situaciones difíciles: Por favor escoge la opción que más se ajuste a ti.",
        "answers": {
            1: "Siento que ante las situaciones difíciles que me rodean no puedo hacer nada.",
            2: "Siento que ante las situaciones difíciles que me rodean podría hacer algo; sin embargo, no logro reponerme.",
            3: "Siento que puedo enfrentar las situaciones difíciles que me rodean y logro reponerme ante ellas, aunque me cueste al principio.",
        },
    },
    {
        "number": "5",
        "dimension": "Dimensión Entorno",
        "label": "Red de amigos y familiares",
        "response_column": "Red de amigos y Familiares: Por favor escoge la opción que más se ajuste a ti.",
        "answers": {
            1: "No cuento con una red de amigos y familiares para tener conversaciones sobre cómo me siento en determinado momento.",
            2: "Cuento con una red de amigos y familiares, pero muy pocas veces tengo conversaciones con ellos sobre cómo me siento.",
            3: "Cuento con una red de amigos y familiares y tengo con ellos, de manera frecuente, conversaciones sobre cómo me siento.",
        },
    },
    {
        "number": "6",
        "dimension": "Dimensión Entorno",
        "label": "Búsqueda de apoyo",
        "response_column": "Búsqueda de apoyo: Por favor escoge la opción que más se ajuste a ti:",
        "answers": {
            1: "Cuando me siento decaído(a), triste y sin ánimo, tiendo a no buscar apoyo de amigos, familiares o profesionales.",
            2: "Cuando me siento decaído(a) o triste y sin ánimo, algunas veces busco apoyo de amigos, familiares o profesionales.",
            3: "Cuando me siento decaído o triste y sin ánimo frecuentemente busco apoyo de amigos, familiares o profesionales.",
        },
    },
    {
        "number": "7",
        "dimension": "Dimensión Entorno",
        "label": "Establecimiento de límites",
        "response_column": "Establecimiento de limites: Por favor escoge la opción que más se ajuste a ti:",
        "answers": {
            1: "No reconozco ni establezco límites con los demás, que me permitan cuidarme a mí mismo(a).",
            2: "Reconozco la importancia de establecer límites con los demás para tener tiempo para cuidarme a mí mismo(a), pero no soy capaz de poner estos limites.",
            3: "Soy capaz de establecer límites con los demás para tener tiempo para cuidarme a mí mismo(a).",
        },
    },
    {
        "number": "8",
        "dimension": "Dimensión Entorno",
        "label": "Consulta profesionales de la salud",
        "response_column": "Consulta a profesionales de la salud: Por favor escoge la opción que más se ajuste a ti",
        "answers": {
            1: "En mi hogar no creemos que es importante consultar el psicólogo o psiquiatra, si alguno de los miembros se siente desanimado, triste o sin deseo de salir adelante o tiene algún problema mental.",
            2: "En mi hogar creemos que solo en casos de urgencia de salud mental es importante consultar el psicólogo o psiquiatra.",
            3: "En mi hogar creemos que es importante consultar el psicólogo y/o psiquiatra, si alguno de los miembros en su vida diaria se siente desanimado, triste o sin deseo de salir adelante.",
        },
    },
)
