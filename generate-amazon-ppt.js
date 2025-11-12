const pptxgen = require("pptxgenjs");

// Create a new presentation
const pres = new pptxgen();

// Amazon brand colors
const AMAZON_ORANGE = "FF9900";
const AMAZON_DARK = "232F3E";
const WHITE = "FFFFFF";
const LIGHT_GRAY = "F3F3F3";

// Slide 1: Title + Online Marketplace & Retail
const slide1 = pres.addSlide();
slide1.background = { color: WHITE };

// Title
slide1.addText("Amazon Products & Services", {
  x: 0.5,
  y: 0.5,
  w: 9,
  h: 1,
  fontSize: 44,
  bold: true,
  color: AMAZON_DARK,
  align: "center"
});

slide1.addText("A Comprehensive Overview", {
  x: 0.5,
  y: 1.3,
  w: 9,
  h: 0.5,
  fontSize: 24,
  color: "666666",
  align: "center"
});

// Orange divider line
slide1.addShape(pres.ShapeType.rect, {
  x: 3.5,
  y: 2.0,
  w: 3,
  h: 0.1,
  fill: { color: AMAZON_ORANGE }
});

// Section 1: Online Marketplace & Retail
slide1.addText("1. Online Marketplace & Retail", {
  x: 0.5,
  y: 2.5,
  w: 9,
  h: 0.5,
  fontSize: 28,
  bold: true,
  color: AMAZON_DARK
});

slide1.addText([
  { text: "Retail Goods: Wide selection including apparel, books, electronics, groceries, health & personal care", options: { bullet: true, fontSize: 16, color: "333333" } },
  { text: "Amazon Basics: Own branded product line", options: { bullet: true, fontSize: 16, color: "333333" } },
  { text: "Amazon Business: B2B supplies for office, cleaning, and IT products", options: { bullet: true, fontSize: 16, color: "333333" } },
  { text: "Whole Foods Market: Chain of supermarkets", options: { bullet: true, fontSize: 16, color: "333333" } }
], {
  x: 0.8,
  y: 3.2,
  w: 8.5,
  h: 2.5,
  lineSpacing: 28
});

// Image placeholder box
slide1.addShape(pres.ShapeType.rect, {
  x: 7.5,
  y: 2.5,
  w: 2,
  h: 1.5,
  fill: { color: LIGHT_GRAY },
  line: { color: "CCCCCC", width: 1 }
});

slide1.addText("📦\nRetail\nImage", {
  x: 7.5,
  y: 2.5,
  w: 2,
  h: 1.5,
  fontSize: 14,
  align: "center",
  valign: "middle",
  color: "999999"
});

// Slide 2: Subscriptions & Digital Services + Devices & Technology
const slide2 = pres.addSlide();
slide2.background = { color: WHITE };

// Section 2: Subscriptions & Digital Services
slide2.addText("2. Subscriptions & Digital Services", {
  x: 0.5,
  y: 0.4,
  w: 9,
  h: 0.5,
  fontSize: 26,
  bold: true,
  color: AMAZON_DARK
});

slide2.addText([
  { text: "Amazon Prime: Free shipping, Prime Video, Prime Music & more benefits", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "Prime Video: Streaming service with Amazon Studios original content", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "Amazon Music: Music streaming service", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "Twitch: Live streaming platform for gaming and entertainment", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "Goodreads: Social media for book lovers", options: { bullet: true, fontSize: 15, color: "333333" } }
], {
  x: 0.8,
  y: 1.0,
  w: 8.5,
  h: 2,
  lineSpacing: 24
});

// Image placeholder for subscriptions
slide2.addShape(pres.ShapeType.rect, {
  x: 7.5,
  y: 0.4,
  w: 2,
  h: 1.3,
  fill: { color: LIGHT_GRAY },
  line: { color: "CCCCCC", width: 1 }
});

slide2.addText("📺\nStreaming\nImage", {
  x: 7.5,
  y: 0.4,
  w: 2,
  h: 1.3,
  fontSize: 14,
  align: "center",
  valign: "middle",
  color: "999999"
});

// Orange divider
slide2.addShape(pres.ShapeType.rect, {
  x: 0.5,
  y: 3.2,
  w: 9,
  h: 0.05,
  fill: { color: AMAZON_ORANGE }
});

// Section 3: Devices & Technology
slide2.addText("3. Devices & Technology", {
  x: 0.5,
  y: 3.5,
  w: 9,
  h: 0.5,
  fontSize: 26,
  bold: true,
  color: AMAZON_DARK
});

slide2.addText([
  { text: "Amazon Devices: Echo speakers, Fire tablets/TVs, Kindle e-readers", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "Alexa: Virtual assistant powering smart devices", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "AWS: Comprehensive cloud computing services (servers, storage, databases)", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "AI Services: Amazon Q Developer, machine learning tools", options: { bullet: true, fontSize: 15, color: "333333" } },
  { text: "Ring: Video doorbells and home security cameras", options: { bullet: true, fontSize: 15, color: "333333" } }
], {
  x: 0.8,
  y: 4.1,
  w: 8.5,
  h: 2,
  lineSpacing: 24
});

// Image placeholder for devices
slide2.addShape(pres.ShapeType.rect, {
  x: 7.5,
  y: 3.5,
  w: 2,
  h: 1.3,
  fill: { color: LIGHT_GRAY },
  line: { color: "CCCCCC", width: 1 }
});

slide2.addText("🔊\nDevices\nImage", {
  x: 7.5,
  y: 3.5,
  w: 2,
  h: 1.3,
  fontSize: 14,
  align: "center",
  valign: "middle",
  color: "999999"
});

// Slide 3: Other Services
const slide3 = pres.addSlide();
slide3.background = { color: WHITE };

// Section 4: Other Services
slide3.addText("4. Other Services", {
  x: 0.5,
  y: 0.5,
  w: 9,
  h: 0.5,
  fontSize: 28,
  bold: true,
  color: AMAZON_DARK
});

slide3.addText([
  { text: "Amazon Pharmacy: Prescription and over-the-counter medications", options: { bullet: true, fontSize: 16, color: "333333" } },
  { text: "Amazon Fresh: Online grocery delivery service", options: { bullet: true, fontSize: 16, color: "333333" } },
  { text: "Amazon Game Studios: Video game development", options: { bullet: true, fontSize: 16, color: "333333" } }
], {
  x: 0.8,
  y: 1.2,
  w: 8.5,
  h: 1.5,
  lineSpacing: 28
});

// Image placeholder for other services
slide3.addShape(pres.ShapeType.rect, {
  x: 7.5,
  y: 0.5,
  w: 2,
  h: 1.5,
  fill: { color: LIGHT_GRAY },
  line: { color: "CCCCCC", width: 1 }
});

slide3.addText("🛒\nServices\nImage", {
  x: 7.5,
  y: 0.5,
  w: 2,
  h: 1.5,
  fontSize: 14,
  align: "center",
  valign: "middle",
  color: "999999"
});

// Summary box
slide3.addShape(pres.ShapeType.rect, {
  x: 1,
  y: 3.2,
  w: 8,
  h: 2.3,
  fill: { color: AMAZON_DARK },
  line: { color: AMAZON_ORANGE, width: 3 }
});

slide3.addText("Amazon's Ecosystem", {
  x: 1.5,
  y: 3.5,
  w: 7,
  h: 0.5,
  fontSize: 24,
  bold: true,
  color: AMAZON_ORANGE,
  align: "center"
});

slide3.addText(
  "From e-commerce to cloud computing, streaming to smart devices, " +
  "Amazon has built a comprehensive ecosystem that touches nearly every " +
  "aspect of modern digital life and commerce.",
  {
    x: 1.5,
    y: 4.2,
    w: 7,
    h: 1.2,
    fontSize: 16,
    color: WHITE,
    align: "center",
    valign: "middle"
  }
);

// Footer on all slides
[slide1, slide2, slide3].forEach((slide, index) => {
  slide.addText(`Slide ${index + 1} of 3`, {
    x: 8.5,
    y: 7,
    w: 1,
    h: 0.3,
    fontSize: 10,
    color: "999999",
    align: "right"
  });
});

// Save the presentation
pres.writeFile({ fileName: "Amazon_Products_Services.pptx" })
  .then(() => {
    console.log("✅ PowerPoint presentation created successfully!");
    console.log("📄 File: Amazon_Products_Services.pptx");
    console.log("\n📝 Note: Image placeholders are included. You can add actual images by:");
    console.log("   1. Opening the PPT file");
    console.log("   2. Replacing the gray placeholder boxes with real images");
    console.log("   3. Suggested images:");
    console.log("      - Slide 1: Amazon boxes/warehouse");
    console.log("      - Slide 2: Prime Video logo, Echo/Alexa devices");
    console.log("      - Slide 3: Amazon Fresh delivery, pharmacy");
  })
  .catch((err) => {
    console.error("❌ Error creating presentation:", err);
  });
