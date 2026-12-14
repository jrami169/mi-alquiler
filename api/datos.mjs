import { handleDatosRequest } from '../lib/server_core.mjs';

export default {
  async fetch(request) {
    return handleDatosRequest(request);
  }
};
