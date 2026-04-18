const mongoose = require("mongoose");

const addressSchema = new mongoose.Schema(
  {
    spRegionId: {
      type: Number,
    },
    spDistrictId: {
      type: Number,
    },
    regionStr: {
      type: String,
      trim: true,
    },
    districtStr: {
      type: String,
      trim: true,
    },
    workInsitution: {
      type: String,
      trim: true,
    },
    workPosition: {
      type: String,
      trim: true,
    },
    neighborhoodStr: {
      type: String,
      trim: true,
    },
  },
  { _id: false },
);

const identitySchema = new mongoose.Schema(
  {
    docType: {
      type: String,
      enum: ["passport", "metric"],
      default: "passport",
    },
    pinfl: {
      type: String,
      trim: true,
    },
    birthDate: {
      type: Date,
    },
    documentType: {
      type: Number,
      enum: [1, 2],
    },
    documentSeries: {
      type: String,
      uppercase: true,
      trim: true,
    },
    documentNumber: {
      type: String,
      trim: true,
    },
  },
  { _id: false },
);

const userSchema = new mongoose.Schema(
  {
    username: {
      type: String,
      required: true,
      unique: true,
      trim: true,
      lowercase: true,
    },
    passwordHash: {
      type: String,
      required: true,
    },
    fullName: {
      type: String,
      trim: true,
    },
    identity: {
      type: identitySchema,
    },
    registeredAt: {
      type: Date,
    },
    lastLoginAt: {
      type: Date,
    },
    lastExternalTokenExpiresAt: {
      type: Date,
    },
    profile: {
      userId: String,
      staffId: String,
      fullName: String,
      roles: [String],
    },
    address: {
      type: addressSchema,
      default: null,
    },
    isDone: {
      type: Boolean,
      default: false,
      index: true,
    },
    bulkMeta: {
      source: {
        type: String,
        trim: true,
      },
      rowNumber: Number,
      lastBulkJobId: String,
    },
    errors: [{
      type: {
        type: String,
        enum: ['not_found_address', 'pinfl_error', 'login_error', 'quiz_error', 'certificate_error', 'other'],
      },
      message: String,
      details: mongoose.Schema.Types.Mixed,
      createdAt: {
        type: Date,
        default: Date.now
      }
    }],
  },
  {
    timestamps: true,
  },
);

module.exports = mongoose.model("User", userSchema);
