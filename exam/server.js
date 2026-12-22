const express = require('express');
const path = require('path');

const app = express();
const PORT = 3001;

app.use(express.static(__dirname));
app.use('/libs', express.static(path.join(__dirname, 'node_modules')));

app.listen(PORT, () => {
  console.log(`Exam Seating Allocation running at http://localhost:${PORT}`);
});
