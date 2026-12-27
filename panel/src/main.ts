import { createApp } from "vue";
import { connect } from "office-ext-sdk";
import {
  defineParts,
  OfficeButton,
  OfficeField,
} from "office-ext-sdk/parts";
import App from "./App.vue";
import "./poll.css";

defineParts(OfficeButton, OfficeField);
void connect().then((app) => createApp(App, { app }).mount("#app"));
