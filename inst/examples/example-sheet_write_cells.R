library(officer)

wb <- read_xlsx()
sheet <- sheet_names(wb)[1]

bold <- fp_text_lite(bold = TRUE)
paragraphs <- list(
  fpar(ftext("Name", bold)),
  fpar(ftext("Value", bold), fp_p = fp_par(text.align = "right")),
  fpar("alpha"),
  fpar("1.5", fp_p = fp_par(text.align = "right"))
)
framed <- fp_cell(border = fp_border(color = "gray40"))

wb <- sheet_write_cells(
  wb,
  value = paragraphs,
  sheet = sheet,
  rows = c(1, 1, 2, 2),
  cols = c(1, 2, 1, 2),
  fp_c = framed
)
print(wb, target = tempfile(fileext = ".xlsx"))
