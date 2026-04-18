const mongoose = require("mongoose");

const authSessionSchema = new mongoose.Schema(
  {
    userId: {
      type: mongoose.Schema.Types.ObjectId,
      ref: "User",
      required: true,
      index: true,
    },
    status: {
      type: String,
      enum: ["active", "revoked", "expired"],
      default: "active",
      index: true,
    },
    internalAccessTokenHash: {
      type: String,
      required: true,
      unique: true,
    },
    internalAccessExpiresAt: {
      type: Date,
      required: true,
      index: true,
    },
    internalRefreshTokenHash: {
      type: String,
      required: true,
      unique: true,
    },
    internalRefreshExpiresAt: {
      type: Date,
      required: true,
      index: true,
    },
    refreshCounter: {
      type: Number,
      default: 0,
    },
    externalAccessToken: {
      type: String,
      default: "",
    },
    externalRefreshToken: {
      type: String,
      default: "",
    },
    externalAccessExpiresAt: {
      type: Date,
      required: true,
    },
    externalClaims: {
      type: mongoose.Schema.Types.Mixed,
      default: null,
    },
    lastUsedAt: {
      type: Date,
      default: Date.now,
    },
  },
  {
    timestamps: true,
  },
);

module.exports = mongoose.model("AuthSession", authSessionSchema);
