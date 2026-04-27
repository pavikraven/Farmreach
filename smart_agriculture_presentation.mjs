import {
  Presentation,
  PresentationFile,
  row,
  column,
  grid,
  layers,
  panel,
  text,
  shape,
  rule,
  fill,
  hug,
  fixed,
  wrap,
  fr,
  auto,
  grow,
  drawSlideToCtx,
} from "file:///C:/Users/PAVIKA%20GARG/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs";
import { Canvas } from "file:///C:/Users/PAVIKA%20GARG/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/node_modules/skia-canvas/lib/index.js";
import fs from "node:fs/promises";
import path from "node:path";

const WIDTH = 1920;
const HEIGHT = 1080;
const OUT_DIR = path.resolve("output");
const PREVIEW_DIR = path.join(OUT_DIR, "previews");
const PPTX_PATH = path.join(OUT_DIR, "smart-agriculture-mobile-apps.pptx");

const colors = {
  cream: "#F7F2E7",
  paper: "#FFFDF9",
  ink: "#17321F",
  muted: "#4A6755",
  sage: "#A9C78E",
  field: "#5D8A45",
  leaf: "#2E6B3A",
  gold: "#D9A441",
  earth: "#B86A31",
  sky: "#8CB8D8",
  haze: "#DCEAF5",
  warning: "#F0C96A",
  problem: "#C65A3A",
  white: "#FFFFFF",
  line: "#D7D1C4",
};

const fonts = {
  display: "Georgia",
  body: "Aptos",
};

function titleText(value, size = 54, width = wrap(1300), color = colors.ink) {
  return text(value, {
    width,
    height: hug,
    style: {
      fontFace: fonts.display,
      fontSize: size,
      bold: true,
      color,
    },
  });
}

function subtitleText(value, width = wrap(1180), color = colors.muted) {
  return text(value, {
    width,
    height: hug,
    style: {
      fontFace: fonts.body,
      fontSize: 24,
      color,
    },
  });
}

function bodyText(value, width = fill, size = 22, color = colors.ink, bold = false) {
  return text(value, {
    width,
    height: hug,
    style: {
      fontFace: fonts.body,
      fontSize: size,
      color,
      bold,
    },
  });
}

function kicker(value) {
  return text(value, {
    width: hug,
    height: hug,
    style: {
      fontFace: fonts.body,
      fontSize: 18,
      bold: true,
      color: colors.leaf,
    },
  });
}

function sourceLine(value) {
  return text(value, {
    width: fill,
    height: hug,
    style: {
      fontFace: fonts.body,
      fontSize: 14,
      color: colors.muted,
    },
  });
}

function bullet(value, marker = colors.field, width = fill) {
  return row(
    { width, height: hug, gap: 14, alignItems: "start" },
    [
      shape({
        width: fixed(12),
        height: fixed(12),
        fill: marker,
        borderRadius: "rounded-full",
      }),
      bodyText(value, fill, 22),
    ],
  );
}

function statPair(number, label, accent = colors.leaf) {
  return column(
    { width: fill, height: hug, gap: 6 },
    [
      text(number, {
        width: fill,
        height: hug,
        style: {
          fontFace: fonts.display,
          fontSize: 52,
          bold: true,
          color: accent,
        },
      }),
      bodyText(label, fill, 18, colors.muted),
    ],
  );
}

function infoPanel(header, lines, fillColor, accent) {
  return panel(
    {
      width: fill,
      height: fill,
      padding: 26,
      fill: fillColor,
      borderRadius: 18,
    },
    column(
      { width: fill, height: fill, gap: 14 },
      [
        text(header, {
          width: fill,
          height: hug,
          style: {
            fontFace: fonts.display,
            fontSize: 28,
            bold: true,
            color: accent,
          },
        }),
        ...lines.map((line) => bullet(line, accent)),
      ],
    ),
  );
}

function backgroundBands() {
  return [
    shape({ width: fill, height: fill, fill: colors.cream }),
    shape({ width: fixed(1920), height: fixed(170), fill: colors.sage }),
    shape({ width: fixed(1920), height: fixed(70), fill: colors.gold }),
  ];
}

function composeSlide(slide, node) {
  slide.compose(node, {
    frame: { left: 0, top: 0, width: WIDTH, height: HEIGHT },
    baseUnit: 8,
  });
}

await fs.mkdir(PREVIEW_DIR, { recursive: true });

const presentation = Presentation.create({
  slideSize: { width: WIDTH, height: HEIGHT },
});

const slide1 = presentation.slides.add();
composeSlide(
  slide1,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.cream }),
      row(
        { width: fill, height: fill, gap: 0 },
        [
          panel(
            {
              width: fixed(700),
              height: fill,
              fill: colors.leaf,
              padding: { x: 84, y: 78 },
            },
            column(
              { width: fill, height: fill, gap: 22, justify: "between" },
              [
                column(
                  { width: fill, height: hug, gap: 18 },
                  [
                    kicker("DIGITAL AGRICULTURE PROJECT"),
                    titleText("How mobile apps help farmers make smarter daily decisions", 62, wrap(520), colors.white),
                    subtitleText(
                      "A research-based presentation on weather prediction, market prices, and crop advisory tools in farming.",
                      wrap(500),
                      "#D7E8D9",
                    ),
                  ],
                ),
                bodyText(
                  "Theme: smart and sustainable agriculture through real-time mobile information",
                  wrap(500),
                  20,
                  "#D7E8D9",
                  true,
                ),
              ],
            ),
          ),
          column(
            { width: fill, height: fill, gap: 28, padding: { x: 56, y: 110 } },
            [
              titleText("Three essential app functions", 40, wrap(860)),
              subtitleText(
                "Farm support apps are most powerful when they connect forecasting, pricing, and agronomic guidance in one decision flow.",
                wrap(860),
              ),
              row(
                { width: fill, height: fill, gap: 22 },
                [
                  panel(
                    {
                      width: fill,
                      height: fill,
                      padding: 24,
                      fill: colors.haze,
                      borderRadius: 22,
                    },
                    column(
                      { width: fill, height: fill, gap: 14 },
                      [
                        text("Weather", {
                          width: fill,
                          height: hug,
                          style: { fontFace: fonts.display, fontSize: 30, bold: true, color: colors.leaf },
                        }),
                        bodyText("Forecasts, rainfall alerts, temperature and wind data guide irrigation, spraying, and harvest timing.", fill, 21),
                      ],
                    ),
                  ),
                  panel(
                    {
                      width: fill,
                      height: fill,
                      padding: 24,
                      fill: "#F6E8C7",
                      borderRadius: 22,
                    },
                    column(
                      { width: fill, height: fill, gap: 14 },
                      [
                        text("Market Prices", {
                          width: fill,
                          height: hug,
                          style: { fontFace: fonts.display, fontSize: 30, bold: true, color: colors.earth },
                        }),
                        bodyText("Daily mandi rates and buyer access help farmers compare markets and avoid distress selling.", fill, 21),
                      ],
                    ),
                  ),
                  panel(
                    {
                      width: fill,
                      height: fill,
                      padding: 24,
                      fill: "#E9F3DF",
                      borderRadius: 22,
                    },
                    column(
                      { width: fill, height: fill, gap: 14 },
                      [
                        text("Crop Advisory", {
                          width: fill,
                          height: hug,
                          style: { fontFace: fonts.display, fontSize: 30, bold: true, color: colors.field },
                        }),
                        bodyText("Fertilizer schedules, pest diagnosis, and disease management turn phones into pocket advisory tools.", fill, 21),
                      ],
                    ),
                  ),
                ],
              ),
            ],
          ),
        ],
      ),
    ],
  ),
);

const slide2 = presentation.slides.add();
composeSlide(
  slide2,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.paper }),
      shape({ width: fixed(1920), height: fixed(160), fill: colors.sage }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(1), fr(1), fr(1)],
          rows: [auto, fr(1), auto],
          columnGap: 28,
          rowGap: 28,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14, columnSpan: 3 },
            [
              kicker("WHY THIS MATTERS"),
              titleText("Mobile technology brings farm decisions closer to real time"),
              subtitleText("Instead of waiting for visits to the mandi or the extension office, farmers can use phones for fast, location-specific decisions."),
            ],
          ),
          infoPanel(
            "1. Weather intelligence",
            [
              "Forecasts reduce guesswork before irrigation or harvesting.",
              "Rain and wind warnings help farmers protect labor, seeds, and inputs.",
              "Local alerts make climate variability easier to manage.",
            ],
            colors.haze,
            colors.leaf,
          ),
          infoPanel(
            "2. Market visibility",
            [
              "Price updates show where rates are stronger across mandis.",
              "Trend tracking helps farmers decide whether to sell now or wait.",
              "Digital trading platforms improve transparency and buyer reach.",
            ],
            "#F8EDCF",
            colors.earth,
          ),
          infoPanel(
            "3. Advisory support",
            [
              "Apps deliver stage-wise guidance on crop care and input use.",
              "Photo-based diagnosis speeds up pest and disease identification.",
              "Vernacular content helps knowledge travel beyond formal training.",
            ],
            "#ECF4E4",
            colors.field,
          ),
          row(
            { width: fill, height: hug, gap: 36, columnSpan: 3 },
            [
              statPair("Faster", "access to decisions during weather or market changes"),
              statPair("Wider", "reach than in-person advisory systems alone", colors.earth),
              statPair("Smarter", "resource use for water, fertilizers, and pesticides", colors.field),
            ],
          ),
        ],
      ),
    ],
  ),
);

const slide3 = presentation.slides.add();
composeSlide(
  slide3,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.cream }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(0.9), fr(1.1)],
          rows: [auto, fr(1), auto],
          columnGap: 42,
          rowGap: 24,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14, columnSpan: 2 },
            [
              kicker("WEATHER PREDICTION"),
              titleText("Forecast apps turn weather data into operational timing"),
              subtitleText("Tools such as Meghdoot and Kisan-focused weather services help farmers line up irrigation, spraying, and harvest work with local conditions."),
            ],
          ),
          panel(
            {
              width: fill,
              height: fill,
              padding: 28,
              fill: colors.haze,
              borderRadius: 24,
            },
            column(
              { width: fill, height: fill, gap: 20 },
              [
                text("Typical planning sequence", {
                  width: fill,
                  height: hug,
                  style: { fontFace: fonts.display, fontSize: 30, bold: true, color: colors.leaf },
                }),
                bullet("Check a five-day forecast for rainfall, wind, temperature, and humidity."),
                bullet("Delay irrigation if rain is likely and avoid wasting water or electricity."),
                bullet("Move harvesting earlier when storms or high humidity may damage mature crops."),
                bullet("Schedule fertilizer and pesticide application when rain is not expected to wash them away."),
              ],
            ),
          ),
          column(
            { width: fill, height: fill, gap: 22 },
            [
              infoPanel(
                "Irrigation planning",
                [
                  "Rain forecasts prevent unnecessary watering.",
                  "Heat and evapotranspiration signals help estimate water demand.",
                ],
                colors.white,
                colors.field,
              ),
              infoPanel(
                "Harvest planning",
                [
                  "Dry weather windows reduce grain moisture and post-harvest losses.",
                  "Storm alerts protect ready crops from lodging and spoilage.",
                ],
                colors.white,
                colors.earth,
              ),
              infoPanel(
                "Risk reduction",
                [
                  "Extreme weather alerts allow faster action for storage, labor, and livestock.",
                  "District and crop-wise advisories connect forecast data to field practice.",
                ],
                colors.white,
                colors.leaf,
              ),
            ],
          ),
          sourceLine("Sources: IMD/ICAR/IITM Meghdoot app materials; Press Information Bureau note on weather-based agro advisories; FAO digital agriculture guidance."),
        ],
      ),
    ],
  ),
);

const slide4 = presentation.slides.add();
composeSlide(
  slide4,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.paper }),
      shape({ width: fixed(1920), height: fixed(140), fill: "#F3E2B5" }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(1), fr(1)],
          rows: [auto, fr(1), auto],
          columnGap: 38,
          rowGap: 28,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14, columnSpan: 2 },
            [
              kicker("MARKET PRICE UPDATES"),
              titleText("Price information improves bargaining and selling decisions"),
              subtitleText("Platforms like eNAM and AgriCentral let farmers compare prices, see arrivals, and widen the set of buyers before deciding where and when to sell."),
            ],
          ),
          column(
            { width: fill, height: fill, gap: 18 },
            [
              infoPanel(
                "How the decision improves",
                [
                  "A farmer checks rates for the same crop in nearby mandis.",
                  "If the local mandi is weak, the farmer can hold, grade, or transport produce strategically.",
                  "Transparent bidding and digital records make negotiation less dependent on rumor.",
                ],
                colors.white,
                colors.earth,
              ),
              row(
                { width: fill, height: hug, gap: 24 },
                [
                  statPair("Compare", "markets before sale", colors.earth),
                  statPair("Track", "price trends over time", colors.leaf),
                ],
              ),
            ],
          ),
          panel(
            {
              width: fill,
              height: fill,
              padding: 28,
              fill: "#FFF9ED",
              borderRadius: 24,
            },
            column(
              { width: fill, height: fill, gap: 20 },
              [
                text("Selling logic with market apps", {
                  width: fill,
                  height: hug,
                  style: { fontFace: fonts.display, fontSize: 30, bold: true, color: colors.earth },
                }),
                rule({ width: fixed(540), stroke: colors.earth, weight: 3 }),
                bullet("See arrival and price data for the crop."),
                bullet("Compare nearby markets or online mandi options."),
                bullet("Judge whether immediate sale or delayed sale is better."),
                bullet("Choose the channel that offers a stronger net return after transport and handling."),
                bodyText("Result: better price discovery, less distress selling, and stronger confidence in negotiations.", fill, 22, colors.earth, true),
              ],
            ),
          ),
          sourceLine("Sources: eNAM official portal and mobile app pages; AgriCentral app listing describing market view and trend tracking."),
        ],
      ),
    ],
  ),
);

const slide5 = presentation.slides.add();
composeSlide(
  slide5,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.cream }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(1), fr(1), fr(1)],
          rows: [auto, fr(1), auto, auto],
          columnGap: 26,
          rowGap: 26,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14, columnSpan: 3 },
            [
              kicker("CROP ADVISORY SERVICES"),
              titleText("Advisory apps act like pocket extension workers"),
              subtitleText("Apps such as Plantix and AgriCentral combine expert guidance, image diagnosis, and local recommendations for fertilizers, pest control, and disease management."),
            ],
          ),
          infoPanel(
            "Diagnose quickly",
            [
              "A photo or symptom check helps identify likely pest or disease problems.",
              "Earlier diagnosis means faster action and lower crop loss.",
            ],
            "#EAF3E5",
            colors.field,
          ),
          infoPanel(
            "Recommend treatment",
            [
              "Apps suggest input use, control measures, and stage-wise crop practices.",
              "Advice can cover fertilizers, crop nutrition, irrigation, and plant protection.",
            ],
            colors.white,
            colors.leaf,
          ),
          infoPanel(
            "Build prevention habits",
            [
              "District alerts and community knowledge help farmers watch for outbreaks.",
              "Preventive guidance encourages targeted use instead of blanket spraying.",
            ],
            "#F7ECD8",
            colors.earth,
          ),
          row(
            { width: fill, height: hug, gap: 28, columnSpan: 3 },
            [
              statPair("Fertilizers", "more accurate timing and dosage can improve efficiency", colors.field),
              statPair("Pests", "targeted control can reduce avoidable chemical use", colors.problem),
              statPair("Diseases", "earlier warnings can protect yield and quality", colors.earth),
            ],
          ),
          text("Sources: Plantix official site and app listing; AgriCentral app listing describing crop care and disease diagnosis.", {
            width: fill,
            height: hug,
            columnSpan: 3,
            style: {
              fontFace: fonts.body,
              fontSize: 14,
              color: colors.muted,
            },
          }),
        ],
      ),
    ],
  ),
);

const slide6 = presentation.slides.add();
composeSlide(
  slide6,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.paper }),
      grid(
        {
         width: fill,
          height: fill,
          columns: [fr(1.4), fr(0.8), fr(0.8), fr(0.9), fr(1.6)],
          rows: [auto, auto, auto, auto, auto, auto, auto],
          columnGap: 10,
          rowGap: 10,
          padding: { x: 88, y: 72 },
        },
        [
          column(
            { width: fill, height: hug, gap: 10, columnSpan: 5 },
            [
              kicker("APP COMPARISON"),
              titleText("Different apps specialize in different farmer needs", 50),
              subtitleText("A strong smart-farming ecosystem usually combines weather, market, and advisory tools instead of relying on a single app."),
            ],
          ),
          ...[
            ["App", "Weather", "Market Prices", "Crop Advisory", "Best use in farming"],
            ["Meghdoot", "Strong", "No", "Weather-based crop/livestock advisories", "Planning irrigation, sowing, spraying, and harvest around local forecasts"],
            ["eNAM", "Limited", "Strong", "No", "Comparing mandi prices, accessing transparent trade, and improving price discovery"],
            ["AgriCentral", "Moderate", "Strong", "Strong", "All-in-one support for price tracking, crop care, and farm decision support"],
            ["Plantix", "Disease alerts", "No", "Strong", "Photo-based pest and disease diagnosis with treatment suggestions"],
          ].flatMap((rowValues, rowIndex) =>
            rowValues.map((value, colIndex) =>
              panel(
                {
                  width: fill,
                  height: fill,
                  padding: 16,
                  fill:
                    rowIndex === 0
                      ? colIndex === 0
                        ? colors.leaf
                        : colors.field
                      : rowIndex % 2 === 0
                        ? "#F8F4EC"
                        : colors.white,
                  borderRadius: 10,
                },
                text(value, {
                  width: fill,
                  height: hug,
                  style: {
                    fontFace: rowIndex === 0 ? fonts.body : colIndex === 0 ? fonts.display : fonts.body,
                    fontSize: rowIndex === 0 ? 20 : colIndex === 0 ? 27 : 18,
                    bold: rowIndex === 0 || colIndex === 0,
                    color: rowIndex === 0 ? colors.white : colors.ink,
                  },
                }),
              ),
            ),
          ),
          text("Sources: official app pages and descriptions for Meghdoot, eNAM, AgriCentral, and Plantix.", {
            width: fill,
            height: hug,
            columnSpan: 5,
            style: {
              fontFace: fonts.body,
              fontSize: 14,
              color: colors.muted,
            },
          }),
        ],
      ),
    ],
  ),
);

const slide7 = presentation.slides.add();
composeSlide(
  slide7,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.cream }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(1), fr(1)],
          rows: [auto, fr(1), auto],
          columnGap: 34,
          rowGap: 28,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14, columnSpan: 2 },
            [
              kicker("ADVANTAGES AND CHALLENGES"),
              titleText("The promise is strong, but adoption still has practical limits"),
              subtitleText("Mobile agriculture works best when digital tools are paired with connectivity, trust, local language support, and extension systems."),
            ],
          ),
          infoPanel(
            "Advantages",
            [
              "Faster access to localized information than traditional channels.",
              "Better timing of water, fertilizer, pesticide, labor, and transport decisions.",
              "Greater transparency in market access and selling choices.",
              "Potential to reduce waste and improve sustainability through precise interventions.",
            ],
            "#E9F2E1",
            colors.field,
          ),
          infoPanel(
            "Challenges",
            [
              "Internet access, smartphone ownership, and power supply remain uneven.",
              "Digital literacy gaps can limit use by older or marginalized farmers.",
              "App advice must stay region-specific, trusted, and regularly updated.",
              "Too many apps can fragment workflows unless systems are integrated well.",
            ],
            "#F8E6D9",
            colors.problem,
          ),
          sourceLine("Interpretive summary based on app capabilities and FAO guidance on digital agriculture adoption."),
        ],
      ),
    ],
  ),
);

const slide8 = presentation.slides.add();
composeSlide(
  slide8,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.paper }),
      shape({ width: fixed(1920), height: fixed(180), fill: colors.sage }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(1), fr(1), fr(1), fr(1)],
          rows: [auto, fr(1), auto],
          columnGap: 20,
          rowGap: 30,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14, columnSpan: 4 },
            [
              kicker("SMART AND SUSTAINABLE AGRICULTURE"),
              titleText("Mobile apps support a more informed, resilient farming system"),
              subtitleText("When used well, mobile technology improves everyday farm management and also strengthens long-term sustainability."),
            ],
          ),
          infoPanel("Data", ["Weather forecasts", "Market prices", "Field symptoms"], colors.white, colors.leaf),
          infoPanel("Decisions", ["Irrigation timing", "Selling strategy", "Input selection"], "#F8F0DD", colors.earth),
          infoPanel("Outcomes", ["Lower avoidable loss", "Improved incomes", "Higher confidence"], "#EAF2E6", colors.field),
          infoPanel("Sustainability", ["Efficient water use", "Targeted agrochemicals", "Climate resilience"], "#E5EFF7", colors.sky),
          row(
            { width: fill, height: hug, gap: 26, columnSpan: 4 },
            [
              statPair("Smart", "because decisions are guided by live information", colors.leaf),
              statPair("Sustainable", "because resources can be used more precisely", colors.field),
              statPair("Inclusive", "when tools are local, affordable, and easy to use", colors.earth),
            ],
          ),
        ],
      ),
    ],
  ),
);

const slide9 = presentation.slides.add();
composeSlide(
  slide9,
  layers(
    { width: fill, height: fill },
    [
      shape({ width: fill, height: fill, fill: colors.cream }),
      grid(
        {
          width: fill,
          height: fill,
          columns: [fr(1)],
          rows: [auto, fr(1)],
          rowGap: 22,
          padding: { x: 88, y: 78 },
        },
        [
          column(
            { width: fill, height: hug, gap: 14 },
            [
              kicker("REFERENCES"),
              titleText("Research sources used in this project", 50),
              subtitleText("These sources were used to ground the presentation in official app descriptions and digital agriculture guidance."),
            ],
          ),
          column(
            { width: fill, height: fill, gap: 16 },
            [
              bullet("Meghdoot app pages and India Science & Technology / PIB materials on weather-based agro advisories.", colors.leaf),
              bullet("eNAM official portal pages on mobile access, farmer benefits, and price discovery.", colors.earth),
              bullet("AgriCentral app listing for market-view and crop-care feature descriptions.", colors.field),
              bullet("Plantix official site and app listing for pest, disease, and treatment guidance capabilities.", colors.problem),
              bullet("FAO digital agriculture materials on the role of mobile tools in market access, resilience, and farm advisory systems.", colors.sky),
            ],
          ),
        ],
      ),
    ],
  ),
);

const pptxBlob = await PresentationFile.exportPptx(presentation);
await pptxBlob.save(PPTX_PATH);

for (let i = 0; i < presentation.slides.items.length; i += 1) {
  const canvas = new Canvas(WIDTH, HEIGHT);
  const ctx = canvas.getContext("2d");
  await drawSlideToCtx(presentation.slides.items[i], presentation, ctx);
  const previewPath = path.join(PREVIEW_DIR, `slide-${String(i + 1).padStart(2, "0")}.png`);
  await fs.writeFile(previewPath, await canvas.png);
}

console.log(`Saved presentation to ${PPTX_PATH}`);
process.exit(0);
