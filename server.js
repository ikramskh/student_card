const express = require('express');
const path = require('path');

const app = express();
const PORT = 3000;

// Serve static files from the current directory
app.use(express.static(__dirname));

// Route for the main viewer page
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'view-presentation.html'));
});

// Route for the content page
app.get('/content', (req, res) => {
    res.sendFile(path.join(__dirname, 'presentation-content.html'));
});

// Route to download the PPTX file
app.get('/download', (req, res) => {
    const file = path.join(__dirname, 'Amazon_Products_Services.pptx');
    res.download(file);
});

app.listen(PORT, () => {
    console.log('🚀 Presentation Viewer Server Started!');
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    console.log(`📊 View your presentation at: http://localhost:${PORT}`);
    console.log(`📄 Direct content view: http://localhost:${PORT}/content`);
    console.log(`📥 Download PPTX: http://localhost:${PORT}/download`);
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    console.log('💡 Press Ctrl+C to stop the server');
});
