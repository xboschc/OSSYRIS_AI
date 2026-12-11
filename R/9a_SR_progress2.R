# SR_progress2.R -----------------------------------------------------------------
# Progress of the systematic review as stacked "funnel" bars, one per stage:
#   level 2 = relevance screening, level 3 = inclusion, level 4 = data extraction.
# Data: 0_Data/SR_progress.xlsx (sheet SR_progress), columns Code, Label, Graph_level, Colour
# and one pair Value_YYYYMMDD / Proportion_YYYYMMDD per snapshot (date of the snapshot).
# sSnapshot selects the snapshot (e.g. "20261203"); NULL = the most recent one.
# The AREA of every rectangle is proportional to "Proportion":
#   - reviewer-specific items (code ending _A / _B) are half the bar height, so their
#     width is 2 x Proportion (Proportion is already value / total / 2 in the sheet);
#   - joint items (_AB and the discrepancies) take the full bar height.
# Layout of each bar (left to right):
#   [negative (AB)] [A lane: negative A | pending A | unclear A | positive A]
#                   [B lane: negative B | pending B | unclear B | positive B]
#   [discrepancies] [positive (AB)]
# The positive (AB) block of each stage (Relevant, Included, Data extracted) is emphasised
# and "zoomed" into the next bar. Labels go inside a block when they fit, outside otherwise.
# Colours: column "Colour" of the sheet (hex, e.g. #1F5F4A), one per row: each bar has its own
# palette, inspired by the final block of the previous bar (Relevant -> bar 2, Included -> bar 3).
# ---------------------------------------------------------------------------------

library(openxlsx)
library(ggplot2)
library(ggrepel)

# ---- data ----------------------------------------------------------------------
sFile <- file.path(getwd(), "0_Data", "SR_progress.xlsx")
dfRaw <- read.xlsx(sFile, sheet = "SR_progress")

sSnapshot <- NULL                                            # e.g. "20261203"; NULL = latest
vDates <- sort(sub("^Value_", "", grep("^Value_[0-9]{8}$", names(dfRaw), value = TRUE)))
if (!length(vDates)) stop("No Value_YYYYMMDD columns in ", sFile)
if (is.null(sSnapshot)) sSnapshot <- tail(vDates, 1)
if (!sSnapshot %in% vDates) stop("Snapshot ", sSnapshot, " not found; available: ", paste(vDates, collapse = ", "))
dfRaw$Value      <- as.numeric(dfRaw[[paste0("Value_", sSnapshot)]])
dfRaw$Proportion <- as.numeric(dfRaw[[paste0("Proportion_", sSnapshot)]])

dDate  <- as.Date(sSnapshot, "%Y%m%d")
nTotal <- dfRaw$Value[dfRaw$Code == "TOT"]

df <- dfRaw[!is.na(dfRaw$Proportion) & dfRaw$Graph_level >= 2, ]
df$Value      <- as.numeric(df$Value)
df$Proportion <- as.numeric(df$Proportion)

# role and reviewer of every item, from its code
df$role <- ifelse(grepl("pending", df$Code), "pending",
           ifelse(grepl("u_[AB]$", df$Code), "unclear",
           ifelse(grepl("dis$", df$Code),    "discrepancy",
           ifelse(grepl("^(IRR|EXC)", df$Code), "negative", "positive"))))
df$reviewer <- ifelse(df$role == "discrepancy", "AB", sub("^.*_(A|B|AB)$", "\\1", df$Code))
df$key      <- paste(df$role, df$reviewer, sep = "_")
df$final    <- df$key == "positive_AB"                     # Relevant / Included / Data extracted

# ---- colours: from the sheet ------------------------------------------------------
if (!"Colour" %in% names(df)) stop("Column 'Colour' not found in ", sFile)
df$fill <- trimws(df$Colour)
bad <- is.na(df$fill) | !grepl("^#[0-9A-Fa-f]{6}$", df$fill)
if (any(bad)) {
  warning("No valid colour (#RRGGBB) for: ", paste(df$Code[bad], collapse = ", "), " - shown in grey")
  df$fill[bad] <- "#BDBDBD"
}
# text colour readable on the fill: white on dark fills, near-black on light ones
lum       <- apply(col2rgb(df$fill), 2, function(v) sum(v * c(.299, .587, .114)))
df$txtcol <- ifelse(lum < 140, "white", "#1A1A1A")
df$line   <- apply(col2rgb(df$fill), 2, function(v) rgb(v[1] * .6, v[2] * .6, v[3] * .6, maxColorValue = 255))

# ---- geometry ------------------------------------------------------------------
# Units of nW, nH and nGap are arbitrary (only their ratios matter); every distance for
# text (margins, paddings, label offsets) is given in INCHES and converted below.
nW   <- 10                      # bar width (all bars equal)
nH   <- 1                       # bar height
nGap <- 2                       # vertical space between bars (room for one row of labels each side)
nFigW <- 11.5; nFigH <- 2       # size of the saved figure (inches)
vLevels <- sort(unique(df$Graph_level))
vYmax   <- setNames(rev(seq_along(vLevels)) * (nH + nGap), vLevels)  # top of each bar

vOrderLane <- c("negative", "pending", "unclear", "positive")
lRects <- lapply(vLevels, function(lv) {
  d    <- df[df$Graph_level == lv, ]
  yTop <- vYmax[[as.character(lv)]]
  yBot <- yTop - nH
  out  <- list()
  x    <- 0
  # left: joint negative
  for (i in which(d$role == "negative" & d$reviewer == "AB")) {
    w <- d$Proportion[i] * nW
    out[[length(out) + 1]] <- data.frame(d[i, ], xmin = x, xmax = x + w, ymin = yBot, ymax = yTop)
    x <- x + w
  }
  # middle: A lane on top, B lane below (half height, double width)
  xLane <- x
  for (r in c("A", "B")) {
    xr <- xLane
    for (role in vOrderLane) {
      for (i in which(d$role == role & d$reviewer == r)) {
        w  <- 2 * d$Proportion[i] * nW
        yb <- if (r == "A") yBot + nH / 2 else yBot
        out[[length(out) + 1]] <- data.frame(d[i, ], xmin = xr, xmax = xr + w, ymin = yb, ymax = yb + nH / 2)
        xr <- xr + w
      }
    }
    x <- max(x, xr)
  }
  # right: discrepancies, then joint positive
  for (role in c("discrepancy", "positive")) {
    for (i in which(d$role == role & d$reviewer == "AB")) {
      w <- d$Proportion[i] * nW
      out[[length(out) + 1]] <- data.frame(d[i, ], xmin = x, xmax = x + w, ymin = yBot, ymax = yTop)
      x <- x + w
    }
  }
  do.call(rbind, out)
})
dfR <- do.call(rbind, lRects)
dfR$area_check <- (dfR$xmax - dfR$xmin) * (dfR$ymax - dfR$ymin) / (nW * nH)  # = Proportion

# ---- text sizes and physical scale ------------------------------------------------
nSize    <- 2.9        # label text size (mm)
nSizeF   <- 3.4        # final categories (Relevant, Included, Data extracted)
nSizeMin <- 2.3        # smallest size used to fit a label inside a block
nSizeSt  <- 3.2        # stage names
inch     <- function(mm) mm / 25.4
charW    <- function(size) .50 * inch(size)          # average character width (in), serif
lineH    <- function(size) 1.12 * inch(size)         # text line height (in)

vStage  <- c("2" = "Relevance\nscreening", "3" = "Inclusion\n(full text)", "4" = "Data\nextraction")
mStage  <- max(nchar(unlist(strsplit(vStage, "\n")))) * charW(nSizeSt) * 1.1 + .12  # stage column (in)
nLabH   <- lineH(nSize) + 2 * 2 / 72                 # height of an outside label (in)
nNudgeI <- nLabH / 2 + .03                           # label centre this far from the bar (in)
nPadV   <- nNudgeI + nLabH / 2 + .02                 # room above the top bar / below the bottom bar

# panel size (in): figure minus plot margins (6+6 pt wide), title + subtitle and margins (high)
nTitleH <- (13 + 9.5) * 1.25 / 72 + (2 + 4) / 72
nPanW   <- nFigW - 12 / 72
nPanH   <- nFigH - nTitleH - 10 / 72
upiX    <- nW * 1.005 / (nPanW - mStage)             # data units per inch
nSpanY  <- max(vYmax) - (min(vYmax) - nH)
upiY    <- nSpanY / (nPanH - 2 * nPadV)
nXmin   <- -mStage * upiX
vYlim   <- c(min(vYmax) - nH - nPadV * upiY, max(vYmax) + nPadV * upiY)
if (nPanH - 2 * nPadV <= .3) warning("Figure too low for bars and labels: increase nFigH")

# ---- labels: inside when they fit (two lines, one line, smaller font), else outside -----
dfR$x   <- (dfR$xmin + dfR$xmax) / 2
dfR$yc  <- (dfR$ymin + dfR$ymax) / 2
dfR$lab <- paste0(dfR$Label, " (", dfR$Value, ")")            # one line outside
wIn <- (dfR$xmax - dfR$xmin) / upiX                          # block size in inches
hIn <- (dfR$ymax - dfR$ymin) / upiY
base <- ifelse(dfR$final, nSizeF, nSize)
dfR$inside <- FALSE; dfR$lab_in <- NA_character_; dfR$size_in <- base
for (s in c(1, .9, .8, nSizeMin / nSize)) {                 # try normal size, then smaller
  sz   <- pmax(base * s, nSizeMin)
  two  <- !dfR$inside & wIn >= pmax(nchar(dfR$Label), nchar(dfR$Value)) * charW(sz) + .06 &
          hIn >= 2 * lineH(sz) + .03
  one  <- !dfR$inside & !two & wIn >= (nchar(dfR$Label) + 1 + nchar(dfR$Value)) * charW(sz) + .06 &
          hIn >= lineH(sz) + .02
  dfR$lab_in[two]  <- paste0(dfR$Label[two], "\n", dfR$Value[two])
  dfR$lab_in[one]  <- paste(dfR$Label[one], dfR$Value[one])
  dfR$size_in[two | one] <- sz[two | one]
  dfR$inside <- dfR$inside | two | one
}

dfR$above <- dfR$reviewer != "B"                              # outside: A / joint above, B below
dfR$y     <- ifelse(dfR$above, dfR$ymax, dfR$ymin)
dfOut  <- dfR[!dfR$inside & dfR$Proportion > 0, ]            # empty blocks: no label
dfOut$nudge <- ifelse(dfOut$above, 1, -1) * nNudgeI * upiY
dfIn   <- dfR[ dfR$inside, ]

# "zoom" lines: joint positive block of one stage -> whole next bar
lZoom <- lapply(seq_len(length(vLevels) - 1), function(k) {
  p <- dfR[dfR$Graph_level == vLevels[k] & dfR$final, ][1, ]
  yNext <- vYmax[[as.character(vLevels[k + 1])]]
  data.frame(x = c(p$xmin, p$xmax), y = p$ymin, xend = c(0, nW), yend = yNext, col = p$fill)
})
dfZoom <- do.call(rbind, lZoom)
dfZoomPoly <- do.call(rbind, lapply(seq_along(lZoom), function(k) {
  z <- lZoom[[k]]
  data.frame(g = k, x = c(z$x[1], z$x[2], z$xend[2], z$xend[1]), y = c(z$y, z$yend), col = z$col[1])
}))

# stage names: left-aligned at the left edge of the panel, where the title also starts
dfStage <- data.frame(x = nXmin, y = vYmax - nH / 2, lab = vStage[names(vYmax)])
cEmph   <- "#F2B705"   # outline of the final categories

# ---- plot ----------------------------------------------------------------------
repel <- function(d) {              # all outside labels in one layer: they avoid each other
  if (!nrow(d)) return(NULL)
  # label filled with the block's colour, text readable on it, line in a darker shade
  geom_label_repel(data = d, aes(x = x, y = y, label = lab, fill = fill, colour = txtcol,
                                 segment.colour = line,
                                 fontface = ifelse(final, "bold", "plain"),
                                 size = ifelse(final, nSizeF, nSize)),
                   nudge_y = d$nudge, direction = "x", family = "serif",
                   label.r = unit(1.5, "pt"), label.size = 0, label.padding = unit(2, "pt"),
                   segment.size = .4, min.segment.length = 0, seed = 1,
                   box.padding = .1, point.padding = 0, max.overlaps = Inf, show.legend = FALSE)
}

pProgress <- ggplot() +
  geom_polygon(data = dfZoomPoly, aes(x, y, group = g, fill = col), alpha = .07) +
  geom_segment(data = dfZoom, aes(x = x, y = y, xend = xend, yend = yend, colour = col),
               linewidth = .5) +
  geom_rect(data = dfR, aes(xmin = xmin, xmax = xmax, ymin = ymin, ymax = ymax, fill = fill),
            colour = "white", linewidth = .4) +
  # emphasis on the final category of each stage: thick golden outline
  geom_rect(data = dfR[dfR$final, ], aes(xmin = xmin, xmax = xmax, ymin = ymin, ymax = ymax),
            fill = NA, colour = cEmph, linewidth = 1.4) +
  geom_text(data = dfIn, aes(x = x, y = yc, label = lab_in, colour = txtcol,
                             fontface = ifelse(final, "bold", "plain"), size = size_in),
            family = "serif", lineheight = .85, show.legend = FALSE) +
  repel(dfOut) +
  geom_text(data = dfStage, aes(x, y, label = lab), hjust = 0, size = nSizeSt, lineheight = .9,
            family = "serif", fontface = "bold", colour = "grey25") +
  scale_fill_identity() +
  scale_colour_identity() +
  scale_size_identity() +
  coord_cartesian(xlim = c(nXmin, nW * 1.005), ylim = vYlim, expand = FALSE, clip = "off") +
  labs(title = "Systematic review progress",
       subtitle = paste0(format(dDate, "%d.%m.%Y"), " · ", nTotal, " records · ",
                         "area of each block proportional to its share of the stage")) +
  theme_void(base_family = "serif") +
  theme(plot.title.position = "panel",                     # title starts where the stage names start
        plot.title = element_text(face = "bold", size = 13, margin = margin(b = 2)),
        plot.subtitle = element_text(colour = "grey35", size = 9.5, margin = margin(b = 4)),
        plot.margin = margin(6, 6, 4, 6))

print(pProgress)

dir.create(file.path(getwd(), "2_Outputs"), showWarnings = FALSE)
ggsave(file.path(getwd(), "2_Outputs", "SR_progress2.png"), pProgress,
       width = nFigW, height = nFigH, dpi = 150, bg = "white")
