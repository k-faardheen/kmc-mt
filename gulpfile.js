"use strict";

const build = require("@microsoft/sp-build-web");
const gulp = require("gulp");

build.addSuppression(
  `Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`
);

// Copy assets from src to lib so webpack can resolve them during bundling
const copyAssets = build.subTask(
  "copy-assets",
  function (gulp, buildOptions, done) {
    return gulp
      .src([
        "src/**/*.{png,jpg,jpeg,gif,svg,woff,woff2,eot,ttf,otf,css}",
        "!src/**/*.ts",
        "!src/**/*.tsx",
      ])
      .pipe(gulp.dest("lib"));
  }
);

build.rig.addPreBuildTask(copyAssets);

var getTasks = build.rig.getTasks;
build.rig.getTasks = function () {
  var result = getTasks.call(build.rig);

  result.set("serve", result.get("serve-deprecated"));

  return result;
};

build.initialize(require("gulp"));
