const mongoose = require("mongoose");

const questionOptionSchema = new mongoose.Schema(
  {
    answerId: {
      type: Number,
      required: true,
    },
    answerText: {
      type: String,
      trim: true,
    },
  },
  { _id: false },
);

const questionSnapshotSchema = new mongoose.Schema(
  {
    quizQuestionId: {
      type: Number,
      required: true,
    },
    questionText: {
      type: String,
      trim: true,
    },
    isMultiple: {
      type: Boolean,
      default: false,
    },
    answers: {
      type: [questionOptionSchema],
      default: [],
    },
  },
  { _id: false },
);

const responseSchema = new mongoose.Schema(
  {
    answerIds: {
      type: [Number],
      default: [],
    },
    updatedAt: {
      type: Date,
      default: Date.now,
    },
  },
  { _id: false },
);

const quizStateSchema = new mongoose.Schema(
  {
    userId: {
      type: mongoose.Schema.Types.ObjectId,
      ref: "User",
      required: true,
      index: true,
    },
    courseId: {
      type: Number,
      required: true,
      index: true,
    },
    quizId: {
      type: Number,
      required: true,
      index: true,
    },
    status: {
      type: String,
      enum: ["draft", "submitted"],
      default: "draft",
    },
    quizMeta: {
      type: mongoose.Schema.Types.Mixed,
      default: {},
    },
    questionBank: {
      type: [questionSnapshotSchema],
      default: [],
    },
    responseMap: {
      type: Map,
      of: responseSchema,
      default: {},
    },
    submitResult: {
      type: mongoose.Schema.Types.Mixed,
      default: null,
    },
    version: {
      type: Number,
      default: 0,
    },
    lastFetchedAt: {
      type: Date,
      default: Date.now,
    },
    lastSubmittedAt: {
      type: Date,
      default: null,
    },
  },
  {
    timestamps: true,
  },
);

quizStateSchema.index({ userId: 1, courseId: 1, quizId: 1 }, { unique: true });

module.exports = mongoose.model("QuizState", quizStateSchema);
