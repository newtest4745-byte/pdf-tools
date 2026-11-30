const { parseDocxQuestionBank } = require('./docxParser');
const { buildMcqPresentation } = require('./pptxBuilder');
const { createMcqSlideGeneratorRouter } = require('./route');

module.exports = {
  parseDocxQuestionBank,
  buildMcqPresentation,
  createMcqSlideGeneratorRouter
};
