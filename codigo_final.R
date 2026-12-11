# =============================================================================
# TICKET DATA: Una aplicación al consumo masivo
# Versión con gráficos de presentación profesional.
#
# Mismo análisis y mismos números que la versión presentada en el concurso.
# Solo cambia la presentación de los gráficos:
#   - un tema ggplot2 único para todas las figuras;
#   - paleta de colores fija (cada canal y cada cluster siempre con su color);
#   - títulos, subtítulos y fuente en español;
#   - números con formato argentino (1.234,5);
#   - nombres de canastas y variables legibles ("Higiene y cosmética");
#   - exportación PNG a 300 dpi con fondo blanco (y PDF vectorial opcional).
#
# Requisito: Base.xlsx en la carpeta del proyecto de RStudio.
# Las figuras y tablas se guardan en la subcarpeta "salidas_pro".
# =============================================================================

# ---- 0. Paquetes y carpetas -------------------------------------------------

paquetes <- c("readxl", "dplyr", "tidyr", "ggplot2", "scales",
              "patchwork", "ggrepel", "FactoMineR")

# Instala solo los paquetes que falten (no reinstala en cada corrida).
faltan <- paquetes[!paquetes %in% rownames(installed.packages())]
if (length(faltan) > 0) install.packages(faltan)

library(readxl)      # leer Excel
library(dplyr)       # manipulación de datos
library(tidyr)       # pivot_longer / pivot_wider
library(ggplot2)     # gráficos
library(scales)      # formato de números en los ejes
library(patchwork)   # varios gráficos en una figura
library(ggrepel)     # etiquetas que no se superponen
library(FactoMineR)  # PCA

salidas <- "salidas_pro"
dir.create(salidas, showWarnings = FALSE)

# ---- 0.1 Estilo común de los gráficos ---------------------------------------

# Cambiar a TRUE para guardar además cada figura en PDF (vectorial, ideal
# para insertar en el informe sin pérdida de calidad).
exportar_pdf <- FALSE

fuente_datos <- "Fuente: elaboración propia con datos de tickets de septiembre de 2019 (AMBA)."

# Colores (texto, grilla y series).
col_texto     <- "#1F2933"
col_secundario <- "#616E7C"
col_grilla    <- "#E4E7EB"
col_destacado <- "#257DE0"
col_alerta    <- "#EC4647"

# Un color por canal y uno por cluster, siempre en el mismo orden.
paleta_canal   <- c("#257DE0", "#F47230")
paleta_cluster <- c("1" = "#257DE0", "2" = "#F47230", "3" = "#00B894",
                    "4" = "#EE7FAC", "5" = "#6A4CE2")
formas_cluster <- c("1" = 16, "2" = 17, "3" = 15, "4" = 18, "5" = 8)
paleta_canasta <- c("#257DE0", "#F47230", "#00B894", "#F2A600",
                    "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647")

tema_pro <- function(base_size = 11) {
  theme_minimal(base_size = base_size) %+replace%
    theme(
      text = element_text(colour = col_texto),
      plot.title = element_text(face = "bold", size = rel(1.25), hjust = 0,
                                margin = margin(b = 4)),
      plot.subtitle = element_text(colour = col_secundario, size = rel(0.95),
                                   hjust = 0, margin = margin(b = 10)),
      plot.caption = element_text(colour = col_secundario, size = rel(0.75),
                                  hjust = 0, margin = margin(t = 10)),
      plot.title.position = "plot",
      plot.caption.position = "plot",
      axis.title = element_text(colour = col_secundario, size = rel(0.9)),
      axis.title.x = element_text(margin = margin(t = 8)),
      axis.title.y = element_text(angle = 90, margin = margin(r = 8)),
      axis.text = element_text(colour = col_secundario, size = rel(0.85)),
      panel.grid.major = element_line(colour = col_grilla, linewidth = 0.4),
      panel.grid.minor = element_blank(),
      legend.position = "top",
      legend.justification = "left",
      legend.title = element_text(face = "bold", size = rel(0.85)),
      legend.text = element_text(size = rel(0.85)),
      strip.text = element_text(face = "bold", size = rel(0.95), hjust = 0,
                                margin = margin(b = 6)),
      plot.margin = margin(12, 16, 10, 12),
      plot.background = element_rect(fill = "white", colour = NA)
    )
}
theme_set(tema_pro())

# Formato de números argentino: punto de miles y coma decimal.
num  <- label_number(big.mark = ".", decimal.mark = ",")
num1 <- label_number(accuracy = 0.1, big.mark = ".", decimal.mark = ",")
num2 <- label_number(accuracy = 0.01, big.mark = ".", decimal.mark = ",")
porc <- label_percent(accuracy = 0.1, big.mark = ".", decimal.mark = ",")

# Nombres legibles para canastas, variables y canales (solo para mostrar).
nombres_lindos <- c(
  "ALIMENTACION" = "Alimentación",
  "BEBIDAS CON ALCOHOL" = "Bebidas con alcohol",
  "BEBIDAS SIN ALCOHOL" = "Bebidas sin alcohol",
  "DESAYUNO Y MERIENDA" = "Desayuno y merienda",
  "HIGIENE Y COSMETICA" = "Higiene y cosmética",
  "IMPULSIVOS" = "Impulsivos",
  "LIMPIEZA DE ROPA Y HOGAR" = "Limpieza de ropa y hogar",
  "PERECEDEROS" = "Perecederos",
  "CantidadEans" = "Cantidad de EAN",
  "CantidadUnidades" = "Cantidad de unidades",
  "Categorias" = "Categorías"
)
lindo <- function(x) {
  x <- as.character(x)
  ifelse(x %in% names(nombres_lindos), nombres_lindos[x], x)
}
canal_lindo <- function(x) {
  x <- tolower(as.character(x))
  paste0(toupper(substr(x, 1, 1)), substr(x, 2, nchar(x)))
}

# Guarda PNG a 300 dpi (y PDF si exportar_pdf = TRUE).
guardar <- function(grafico, nombre, ancho, alto) {
  ggsave(file.path(salidas, paste0(nombre, ".png")), grafico,
         width = ancho, height = alto, dpi = 300, bg = "white")
  if (exportar_pdf) {
    ggsave(file.path(salidas, paste0(nombre, ".pdf")), grafico,
           width = ancho, height = alto, device = cairo_pdf)
  }
}

# ---- 1. Lectura y depuración de la base --------------------------------------
# (Las advertencias de read_excel sobre "Fecha" son esperables: la fecha de
# las cadenas no está disponible y no se usa en el informe.)

scentia <- read_excel("Base.xlsx") %>%
  rename(
    TipoCanal = `Tipo de canal`,
    TotalTicket = `TotalTicket en $`
  )

Base <- scentia %>%
  filter(
    TotalTicket >= 0.02,     # sin tickets negativos ni casi nulos
    CantidadUnidades > 0,    # sin cantidades nulas o negativas
    PrecioMaximo < 60000     # límite de precio
  )

# Control del corte de PrecioMaximo (no figura en el informe).
g_disp <- ggplot(filter(scentia, TotalTicket >= 0.02, CantidadUnidades > 0),
                 aes(TotalTicket, PrecioMaximo)) +
  geom_point(alpha = 0.25, size = 0.8, colour = col_destacado) +
  geom_hline(yintercept = 60000, linetype = "dashed", colour = col_alerta,
             linewidth = 0.6) +
  annotate("label", x = Inf, y = 60000, label = "Corte: $ 60.000",
           hjust = 1.05, vjust = -0.4, size = 3.2, colour = col_alerta,
           fill = "white", linewidth = 0) +
  scale_x_continuous(labels = num) +
  scale_y_continuous(labels = num) +
  labs(title = "Control del corte de precio máximo",
       subtitle = "Se excluyen los tickets con un precio máximo de $ 60.000 o más",
       x = "Total del ticket ($)", y = "Precio máximo del ticket ($)",
       caption = fuente_datos)
print(g_disp)
guardar(g_disp, "control_dispersion_total_preciomax", 8, 5.5)

canastas <- c(
  "ALIMENTACION", "BEBIDAS CON ALCOHOL", "BEBIDAS SIN ALCOHOL",
  "DESAYUNO Y MERIENDA", "HIGIENE Y COSMETICA", "IMPULSIVOS",
  "LIMPIEZA DE ROPA Y HOGAR", "PERECEDEROS"
)

vars_pca <- c("CantidadEans", "CantidadUnidades", "Categorias", canastas)

requeridas <- c("TipoCanal", "DiaSemana", "TotalTicket", vars_pca)
faltantes <- setdiff(requeridas, names(Base))
if (length(faltantes) > 0) {
  stop("Faltan columnas en Base: ", paste(faltantes, collapse = ", "))
}

if (nrow(Base) == 0) {
  stop("Base no contiene tickets después de la depuración.")
}

numericas <- c("TotalTicket", vars_pca)
no_numericas <- numericas[!vapply(Base[numericas], is.numeric, logical(1))]
if (length(no_numericas) > 0) {
  stop("Estas columnas deben ser numéricas: ",
       paste(no_numericas, collapse = ", "))
}

# Días de la semana en orden (reconoce "Miercoles", "Miércoles", "MIERCOLES").
dias <- c("Lunes", "Martes", "Miércoles", "Jueves",
          "Viernes", "Sábado", "Domingo")

normalizar_dia <- function(x) {
  x <- tolower(trimws(as.character(x)))
  chartr("áéíóúü", "aeiouu", x)
}

indice_dia <- match(normalizar_dia(Base$DiaSemana), normalizar_dia(dias))
if (anyNA(indice_dia)) {
  stop("DiaSemana contiene valores vacíos o no reconocidos. Revisá: ",
       paste(unique(as.character(Base$DiaSemana[is.na(indice_dia)])),
             collapse = ", "))
}
Base$DiaSemana <- factor(dias[indice_dia], levels = dias)

# Canal como factor, con un color fijo para cada uno.
Base$TipoCanal <- factor(Base$TipoCanal)
names(paleta_canal) <- levels(Base$TipoCanal)[1:2]
escala_canal_fill <- scale_fill_manual(values = paleta_canal,
                                       labels = canal_lindo, name = "Tipo de canal")
escala_canal_col  <- scale_colour_manual(values = paleta_canal,
                                         labels = canal_lindo, name = "Tipo de canal")

cat("Tickets tras la depuración:", nrow(Base), "\n")
print(table(Base$TipoCanal))

# ---- 2. Gráfico 1: tickets y monto por día de la semana y canal ------------
# Como en el informe:
#   - tickets: total del mes para cada día de la semana;
#   - monto: promedio por día, en miles de pesos (total del mes dividido por
#     la cantidad de veces que aparece ese día en septiembre de 2019:
#     5 lunes, 5 domingos y 4 de cada uno de los demás días).
dias_en_mes <- c(Lunes = 5, Martes = 4, "Miércoles" = 4, Jueves = 4,
                 Viernes = 4, "Sábado" = 4, Domingo = 5)

ventas_semana <- Base %>%
  group_by(TipoCanal, DiaSemana) %>%
  summarise(
    n_tickets = n(),
    venta = sum(TotalTicket, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  mutate(
    monto_miles = venta / 1000 / dias_en_mes[as.character(DiaSemana)]
  )

print(ventas_semana)

barras <- function(y, etiqueta, titulo) {
  ggplot(ventas_semana, aes(x = DiaSemana, y = .data[[y]], fill = TipoCanal)) +
    geom_col(position = position_dodge(width = 0.8), width = 0.75) +
    scale_x_discrete(drop = FALSE) +
    scale_y_continuous(labels = num, expand = expansion(mult = c(0, 0.06))) +
    escala_canal_fill +
    labs(x = NULL, y = etiqueta, subtitle = titulo) +
    theme(panel.grid.major.x = element_blank(),
          plot.subtitle = element_text(face = "bold", colour = col_texto,
                                       size = rel(1.05), hjust = 0))
}

g1 <- barras("n_tickets", "Tickets emitidos en el mes", "Tickets emitidos")
g2 <- barras("monto_miles", "Miles de $ por día", "Monto ingresado promedio por día")

grafico1 <- (g1 | g2) +
  plot_layout(guides = "collect") +
  plot_annotation(
    title = "Ventas según día de la semana y tipo de canal",
    subtitle = "El monto promedio divide el total del mes por la cantidad de veces que aparece cada día (5 lunes y 5 domingos)",
    caption = fuente_datos
  ) &
  theme(legend.position = "top")
print(grafico1)
guardar(grafico1, "grafico1_ventas_semana", 11, 5.5)

# ---- 3. Tabla 1 y Gráfico 2: cuantiles y box-plots por canal ---------------

vars_tabla1 <- c("CantidadEans", "Categorias", "CantidadUnidades")

tabla1 <- Base %>%
  group_by(TipoCanal) %>%
  summarise(
    across(
      all_of(vars_tabla1),
      list(
        q25 = ~ quantile(.x, 0.25, names = FALSE),
        q50 = ~ quantile(.x, 0.50, names = FALSE),
        q75 = ~ quantile(.x, 0.75, names = FALSE),
        q100 = ~ max(.x)
      ),
      .names = "{.col}_{.fn}"
    ),
    .groups = "drop"
  )

print(tabla1, width = Inf)
write.csv(tabla1, file.path(salidas, "tabla1_cuantiles_canal.csv"),
          row.names = FALSE, fileEncoding = "UTF-8")

caja <- function(variable, etiqueta) {
  ggplot(Base, aes(x = .data[[variable]], y = TipoCanal, fill = TipoCanal)) +
    geom_boxplot(width = 0.55, alpha = 0.85, colour = col_texto,
                 linewidth = 0.35, outlier.size = 0.6, outlier.alpha = 0.25,
                 outlier.colour = col_secundario) +
    scale_x_continuous(labels = num) +
    scale_y_discrete(labels = canal_lindo) +
    escala_canal_fill +
    labs(x = NULL, y = NULL, subtitle = etiqueta) +
    theme(legend.position = "none",
          panel.grid.major.y = element_blank(),
          plot.subtitle = element_text(face = "bold", colour = col_texto,
                                       size = rel(1.05), hjust = 0))
}

grafico2 <- (caja("CantidadEans", "Cantidad de EAN") |
               (caja("Categorias", "Cantidad de categorías") +
                  theme(axis.text.y = element_blank())) |
               (caja("CantidadUnidades", "Cantidad de unidades") +
                  theme(axis.text.y = element_blank()))) +
  plot_annotation(
    title = "Tamaño de los tickets según tipo de canal",
    subtitle = "Distribución por ticket: la caja abarca del cuartil 1 al 3 y la línea central es la mediana",
    caption = fuente_datos
  )
print(grafico2)
guardar(grafico2, "grafico2_boxplots_canal", 12, 4.8)

# ---- 4. Gráficos 3 y 4: categorías promedio por ticket en cada canasta -----

canasta_canal <- Base %>%
  group_by(TipoCanal) %>%
  summarise(across(all_of(canastas), mean)) %>%
  pivot_longer(-TipoCanal, names_to = "Canasta", values_to = "prom")

# Canastas ordenadas de mayor a menor promedio (para leer de arriba hacia abajo).
orden_canasta <- canasta_canal %>%
  group_by(Canasta) %>%
  summarise(m = mean(prom)) %>%
  arrange(m) %>%
  pull(Canasta)

g3 <- ggplot(canasta_canal,
             aes(x = prom, y = factor(Canasta, levels = orden_canasta),
                 fill = TipoCanal)) +
  geom_col(position = position_dodge(width = 0.8), width = 0.75) +
  geom_text(aes(label = num2(prom)),
            position = position_dodge(width = 0.8),
            hjust = -0.15, size = 3, colour = col_secundario) +
  scale_y_discrete(labels = lindo) +
  scale_x_continuous(labels = num1, expand = expansion(mult = c(0, 0.12))) +
  escala_canal_fill +
  labs(title = "Composición de la compra según tipo de canal",
       subtitle = "Categorías promedio por ticket en cada canasta",
       x = "Categorías promedio por ticket", y = NULL,
       caption = fuente_datos) +
  theme(panel.grid.major.y = element_blank())
print(g3)
guardar(g3, "grafico3_canastas", 9, 6)

canasta_dia <- Base %>%
  group_by(TipoCanal, DiaSemana) %>%
  summarise(across(all_of(canastas), mean), .groups = "drop") %>%
  pivot_longer(all_of(canastas), names_to = "Canasta", values_to = "prom")

g4 <- ggplot(canasta_dia,
             aes(DiaSemana, prom, colour = Canasta, group = Canasta)) +
  geom_line(linewidth = 0.8) +
  geom_point(size = 2, stroke = 0.6, fill = "white", shape = 21) +
  facet_wrap(~TipoCanal, labeller = as_labeller(canal_lindo)) +
  scale_colour_manual(values = setNames(paleta_canasta, canastas),
                      labels = lindo, name = "Canasta") +
  scale_x_discrete(labels = function(x) substr(x, 1, 3)) +
  scale_y_continuous(labels = num1) +
  labs(title = "Composición de la compra a lo largo de la semana",
       subtitle = "Categorías promedio por ticket en cada canasta, por día y tipo de canal",
       x = NULL, y = "Categorías promedio por ticket",
       caption = fuente_datos) +
  theme(legend.position = "right",
        legend.justification = "center",
        panel.spacing = unit(1.5, "lines"))
print(g4)
guardar(g4, "grafico4_canastas_dia", 11, 5.5)

# ---- 5. Componentes principales (Gráficos 5, 6, 7 y Anexo: Gráfico 9, -----
# ----    Tablas 3 y 4) ------------------------------------------------------

# Se sacan scores de corridas anteriores, si los hubiera.
Base <- Base[, !grepl("^CP[0-9]", names(Base))]

# Filas completas en las variables de la PCA.
filas_pca <- complete.cases(Base[, vars_pca])
Base <- Base[filas_pca, ]
X <- as.data.frame(Base[, vars_pca])

# Gráfico 5: correlación entre variables (matriz triangular con valores).
matriz_cor <- cor(X)
cor_largo <- as.data.frame(as.table(matriz_cor)) %>%
  setNames(c("v1", "v2", "r")) %>%
  mutate(i = match(v1, vars_pca), j = match(v2, vars_pca)) %>%
  filter(i < j)

g5 <- ggplot(cor_largo,
             aes(x = factor(v2, levels = vars_pca),
                 y = factor(v1, levels = rev(vars_pca)), fill = r)) +
  geom_tile(colour = "white", linewidth = 1) +
  geom_text(aes(label = num2(r),
                colour = abs(r) > 0.5), size = 2.9, show.legend = FALSE) +
  scale_fill_gradient2(low = "#C0392B", mid = "#F5F5F5", high = "#1F5FAD",
                       midpoint = 0, limits = c(-1, 1), labels = num1,
                       name = "Correlación") +
  scale_colour_manual(values = c("FALSE" = col_texto, "TRUE" = "white")) +
  scale_x_discrete(labels = lindo, position = "top") +
  scale_y_discrete(labels = lindo) +
  coord_fixed() +
  labs(title = "Correlación entre las variables del análisis",
       subtitle = "Coeficiente de correlación de Pearson entre pares de variables",
       x = NULL, y = NULL, caption = fuente_datos) +
  theme(panel.grid.major = element_blank(),
        axis.text.x.top = element_text(angle = 45, hjust = 0, vjust = 0),
        legend.position = "right",
        legend.justification = "center",
        legend.key.height = unit(1.6, "cm"))
print(g5)
guardar(g5, "grafico5_correlaciones", 9, 8.5)

# Se estiman todos los componentes (para la Tabla 3 y el scree completo).
base_cp <- PCA(X, scale.unit = TRUE, ncp = ncol(X), graph = FALSE)

# Anexo A1 - Tabla 3: autovalores y % de varianza acumulada.
tabla3 <- round(base_cp$eig[1:5, c(1, 3)], 2)
print(tabla3)

# Anexo A1 - Gráfico 9: scree de componentes principales.
scree <- data.frame(
  cp = seq_len(nrow(base_cp$eig)),
  var = base_cp$eig[, 2] / 100
) %>%
  mutate(retenido = cp <= 3)

g9 <- ggplot(scree, aes(factor(cp), var)) +
  geom_col(aes(fill = retenido), width = 0.7) +
  geom_line(aes(group = 1), colour = col_texto, linewidth = 0.5) +
  geom_point(colour = col_texto, size = 1.8) +
  geom_text(aes(label = porc(var)), vjust = -0.9, size = 3,
            colour = col_secundario) +
  scale_fill_manual(values = c("TRUE" = col_destacado, "FALSE" = "#C3CAD3"),
                    labels = c("TRUE" = "Componentes retenidos",
                               "FALSE" = "Resto"),
                    breaks = c("TRUE", "FALSE"), name = NULL) +
  scale_y_continuous(labels = label_percent(decimal.mark = ","),
                     expand = expansion(mult = c(0, 0.12))) +
  labs(title = "Varianza explicada por cada componente principal",
       subtitle = paste0("Los 3 primeros componentes explican el ",
                         porc(sum(scree$var[1:3])), " de la varianza total"),
       x = "Componente principal", y = "Porcentaje de varianza explicada",
       caption = fuente_datos) +
  theme(panel.grid.major.x = element_blank())
print(g9)
guardar(g9, "grafico9_scree_pca", 8, 5)

# Anexo A2 - Tabla 4: correlaciones variable-componente (3 componentes).
tabla4 <- round(base_cp$var$cor[, 1:3], 2)
print(tabla4)

# Gráfico 6: cargas de las variables en cada par de componentes
# (círculo de correlaciones; el color indica la contribución en el plano).
pares <- list(c(1, 2), c(1, 3), c(2, 3))
var_exp <- base_cp$eig[, 2]
eje <- function(k) paste0("Componente ", k, " (", num1(var_exp[k]), "%)")

# Contribución de cada variable en un plano (como factoextra).
contrib_plano <- function(ejes) {
  eig <- base_cp$eig[ejes, 1]
  (base_cp$var$contrib[, ejes[1]] * eig[1] +
     base_cp$var$contrib[, ejes[2]] * eig[2]) / sum(eig)
}
# Misma escala de color en los tres planos (una sola leyenda).
max_contrib <- max(sapply(pares, contrib_plano))

circulo <- data.frame(t = seq(0, 2 * pi, length.out = 200)) %>%
  mutate(x = cos(t), y = sin(t))

cargas <- function(ejes) {
  a <- ejes[1]; b <- ejes[2]
  d <- data.frame(
    variable = rownames(base_cp$var$coord),
    x = base_cp$var$coord[, a],
    y = base_cp$var$coord[, b],
    contrib = contrib_plano(ejes)
  )
  ggplot(d) +
    geom_path(data = circulo, aes(x, y), colour = "#C3CAD3", linewidth = 0.4) +
    geom_hline(yintercept = 0, colour = "#C3CAD3", linewidth = 0.3) +
    geom_vline(xintercept = 0, colour = "#C3CAD3", linewidth = 0.3) +
    geom_segment(aes(x = 0, y = 0, xend = x, yend = y, colour = contrib),
                 arrow = arrow(length = unit(0.18, "cm"), type = "closed"),
                 linewidth = 0.6) +
    geom_text_repel(aes(x, y, label = lindo(variable)), size = 2.9,
                    colour = col_texto, seed = 1, max.overlaps = Inf,
                    min.segment.length = 0.3, box.padding = 0.35) +
    scale_colour_gradient(low = "#A9CBF2", high = "#0B3D80",
                          limits = c(0, max_contrib),
                          labels = num, name = "Contribución\nal plano (%)") +
    scale_x_continuous(labels = num1) +
    scale_y_continuous(labels = num1) +
    coord_fixed(xlim = c(-1.1, 1.1), ylim = c(-1.1, 1.1)) +
    labs(x = eje(a), y = eje(b)) +
    theme(panel.grid.major = element_blank())
}

g6 <- wrap_plots(c(lapply(pares, cargas), list(guide_area())), ncol = 2) +
  plot_layout(guides = "collect") +
  plot_annotation(
    title = "Cargas de las variables en los componentes principales",
    subtitle = "Cuanto más larga la flecha, mejor representada está la variable en ese plano",
    caption = fuente_datos
  ) &
  theme(legend.position = "right", legend.justification = "center")
print(g6)
guardar(g6, "grafico6_cargas", 11, 10)

# Scores de los tickets en los 3 primeros componentes.
scores <- as.data.frame(base_cp$ind$coord[, 1:3])
names(scores) <- c("CP1", "CP2", "CP3")
Base <- bind_cols(Base, scores)

dispersion_cp <- function(ejes, color) {
  x <- paste0("CP", ejes[1])
  y <- paste0("CP", ejes[2])
  ggplot(Base, aes(.data[[x]], .data[[y]], colour = .data[[color]])) +
    geom_hline(yintercept = 0, colour = "#9AA5B1", linewidth = 0.3) +
    geom_vline(xintercept = 0, colour = "#9AA5B1", linewidth = 0.3) +
    geom_point(size = 0.6, alpha = 0.35, stroke = 0.3) +
    scale_x_continuous(labels = num) +
    scale_y_continuous(labels = num) +
    labs(x = eje(ejes[1]), y = eje(ejes[2]))
}

# Gráfico 7: scores según tipo de canal.
g7_lista <- lapply(pares, function(p) {
  dispersion_cp(p, "TipoCanal") +
    facet_wrap(~TipoCanal, labeller = as_labeller(canal_lindo)) +
    escala_canal_col +
    theme(legend.position = "none")
})
g7 <- wrap_plots(g7_lista, ncol = 1) +
  plot_annotation(
    title = "Ubicación de los tickets en los componentes principales, según tipo de canal",
    subtitle = "Cada punto es un ticket",
    caption = fuente_datos
  )
print(g7)
guardar(g7, "grafico7_scores_canal", 10, 12)

# ---- 6. Cluster k-medias (Anexo A3: Gráficos 10 y 11; Anexo A4; Gráfico 8) --

# Control: Base y X deben tener las mismas filas (los clusters se pegan a Base).
stopifnot(nrow(Base) == nrow(X))

# Variables de la PCA estandarizadas.
df <- scale(X)

if (any(!is.finite(df))) {
  stop("La matriz estandarizada contiene valores faltantes o infinitos.")
}

# Anexo A3: k-medias de 1 a 15 clusters para el codo.
# (Puede demorar algunos minutos con toda la base.)
ks <- 1:15

set.seed(123)
fit <- lapply(ks, function(k) {
  kmeans(df, centers = k, nstart = 20, iter.max = 100, algorithm = "Lloyd")
})

codo <- data.frame(
  k = ks,
  intra_total = vapply(fit, function(m) m$tot.withinss, numeric(1)),
  entre = vapply(fit, function(m) m$betweenss, numeric(1))
)
# Como en el informe: intra-cluster promedio por cluster (Gráfico 11).
codo$intra_prom <- codo$intra_total / codo$k
print(codo)

# Gráfico 10: scree para cluster (suma de cuadrados intra-cluster total).
g10 <- ggplot(codo, aes(k, intra_total)) +
  geom_line(colour = col_destacado, linewidth = 0.9) +
  geom_point(colour = col_destacado, size = 2.4) +
  geom_point(data = filter(codo, k == 5), colour = col_alerta, size = 4.5,
             shape = 21, stroke = 1.2) +
  annotate("text", x = 5.4, y = codo$intra_total[codo$k == 5],
           label = "Solución elegida: 5 clusters", hjust = 0, vjust = -0.8,
           size = 3.3, colour = col_alerta, fontface = "bold") +
  scale_x_continuous(breaks = ks) +
  scale_y_continuous(labels = num) +
  labs(title = "Método del codo para elegir la cantidad de clusters",
       subtitle = "Suma de cuadrados dentro de los clusters según la cantidad de clusters",
       x = "Número de clusters", y = "Suma de cuadrados intra-cluster",
       caption = fuente_datos) +
  theme(panel.grid.major.x = element_blank())
print(g10)
guardar(g10, "grafico10_scree_cluster", 8, 5)

# Gráfico 11: suma de cuadrados entre e intra (log10), de 2 a 8 clusters.
g11 <- codo %>%
  filter(k >= 2, k <= 8) %>%
  select(k, Entre = entre, Intra = intra_prom) %>%
  pivot_longer(c(Entre, Intra), names_to = "Medida", values_to = "valor") %>%
  ggplot(aes(factor(k), log10(valor), fill = Medida)) +
  geom_col(position = position_dodge(width = 0.8), width = 0.75) +
  geom_text(aes(label = num2(log10(valor))),
            position = position_dodge(width = 0.8), vjust = -0.5, size = 2.8,
            colour = col_secundario) +
  scale_fill_manual(values = c(Entre = "#257DE0", Intra = "#F47230"),
                    labels = c(Entre = "Entre clusters",
                               Intra = "Intra-cluster (promedio por cluster)"),
                    name = NULL) +
  scale_y_continuous(labels = num1, expand = expansion(mult = c(0, 0.08))) +
  labs(title = "Separación entre clusters y homogeneidad dentro de ellos",
       subtitle = "Suma de cuadrados en escala logarítmica (base 10), de 2 a 8 clusters",
       x = "Número de clusters", y = "log10 de la suma de cuadrados",
       caption = fuente_datos) +
  theme(panel.grid.major.x = element_blank())
print(g11)
guardar(g11, "grafico11_entre_intra", 8, 5)

# Solución elegida: 5 clusters.
set.seed(123)
k5 <- kmeans(df, centers = 5, nstart = 25, iter.max = 100, algorithm = "Lloyd")

# Numerar los clusters como en el informe (k-medias los numera al azar):
#   1 = gran volumen (más eans)
#   2 = más bebidas sin alcohol
#   3 = más bebidas con alcohol
#   4 = compras pequeñas sin bebidas
#   5 = volumen moderado
cen <- k5$centers
c1 <- which.max(cen[, "CantidadEans"])
c2 <- which.max(cen[, "BEBIDAS SIN ALCOHOL"])
c3 <- which.max(cen[, "BEBIDAS CON ALCOHOL"])
resto <- setdiff(1:5, c(c1, c2, c3))
c5 <- resto[which.max(cen[resto, "CantidadEans"])]
c4 <- setdiff(resto, c5)
orden <- c(c1, c2, c3, c4, c5)

if (length(unique(orden)) != 5) {
  stop("Los clusters no coinciden con los perfiles del informe. Revisá k5$centers.")
}

Base$cluster <- factor(match(k5$cluster, orden), levels = 1:5)

# Anexo A4: normalidad de los centroides y Kruskal-Wallis entre clusters.
centroides <- data.frame(
  clu = factor(rep(1:5, times = ncol(cen))),
  med = as.vector(cen[orden, ])
)
print(shapiro.test(centroides$med))
print(kruskal.test(med ~ clu, data = centroides))

# Gráfico 8: scores destacando los clusters.
# Además del color, cada cluster tiene su forma y su número escrito en el
# centro del grupo, para que se distingan también impreso en blanco y negro.
etiquetas_cluster <- c("1" = "1 · Gran volumen",
                       "2" = "2 · Bebidas sin alcohol",
                       "3" = "3 · Bebidas con alcohol",
                       "4" = "4 · Compras pequeñas",
                       "5" = "5 · Volumen moderado")

centro_cp <- Base %>%
  group_by(cluster) %>%
  summarise(across(c(CP1, CP2, CP3), mean), .groups = "drop")

g8_lista <- lapply(pares, function(p) {
  x <- paste0("CP", p[1]); y <- paste0("CP", p[2])
  dispersion_cp(p, "cluster") +
    aes(shape = cluster) +
    geom_label(data = centro_cp,
               aes(.data[[x]], .data[[y]], label = cluster),
               colour = col_texto, fill = "white", size = 3.4,
               fontface = "bold", linewidth = 0.3, inherit.aes = FALSE) +
    scale_colour_manual(values = paleta_cluster, labels = etiquetas_cluster,
                        name = "Cluster") +
    scale_shape_manual(values = formas_cluster, labels = etiquetas_cluster,
                       name = "Cluster") +
    guides(colour = guide_legend(override.aes = list(size = 3, alpha = 1)))
})
g8 <- wrap_plots(c(g8_lista, list(guide_area())), ncol = 2) +
  plot_layout(guides = "collect") +
  plot_annotation(
    title = "Ubicación de los tickets en los componentes principales, según cluster",
    subtitle = "El recuadro con el número marca el centro de cada cluster",
    caption = fuente_datos
  ) &
  theme(legend.position = "right")
print(g8)
guardar(g8, "grafico8_scores_cluster", 11, 10)

# ---- 7. Descripción de los clusters (Tabla 2 y Anexo A5: Tablas 5 a 9) -----

# Porcentaje de tickets en cada cluster (citado en el texto).
tamano <- Base %>%
  count(cluster, name = "n") %>%
  mutate(porc = round(100 * n / sum(n), 1))
print(tamano)

# Tabla 2: porcentaje de tickets de cada cluster según tipo de canal.
canal_cluster <- Base %>%
  count(cluster, TipoCanal, name = "n") %>%
  group_by(cluster) %>%
  mutate(porc = round(100 * n / sum(n), 1)) %>%
  ungroup()

tabla2 <- canal_cluster %>%
  select(TipoCanal, cluster, porc) %>%
  pivot_wider(names_from = cluster, values_from = porc,
              names_prefix = "Cluster ")
print(tabla2)
write.csv(tabla2, file.path(salidas, "tabla2_canal_por_cluster.csv"),
          row.names = FALSE, fileEncoding = "UTF-8")

# Tablas 5 a 9: estadísticas simples de cada variable por cluster.
resumen_clusters <- Base %>%
  group_by(cluster) %>%
  summarise(
    across(
      all_of(vars_pca),
      list(
        media = mean,
        sd = sd,
        min = min,
        mediana = median,
        max = max
      ),
      .names = "{.col}_{.fn}"
    ),
    .groups = "drop"
  ) %>%
  pivot_longer(
    cols = -cluster,
    names_to = c("Variable", "Estadistico"),
    names_pattern = "^(.*)_(media|sd|min|mediana|max)$",
    values_to = "valor"
  ) %>%
  pivot_wider(names_from = Estadistico, values_from = valor) %>%
  mutate(Variable = factor(Variable, levels = vars_pca)) %>%
  arrange(cluster, Variable)

for (i in 1:5) {
  cat("\nTabla", i + 4, "- Cluster", i, "\n")
  print(as.data.frame(filter(resumen_clusters, cluster == i)[, -1]),
        digits = 3, row.names = FALSE)
  print(as.data.frame(filter(canal_cluster, cluster == i)[, c("TipoCanal", "porc")]),
        row.names = FALSE)
}

write.csv(resumen_clusters, file.path(salidas, "tablas5a9_resumen_clusters.csv"),
          row.names = FALSE, fileEncoding = "UTF-8")
