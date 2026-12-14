import { handleAuthRequest } from '../lib/server_core.mjs';

export default {
  async fetch(request) {
    return handleAuthRequest(request);
  }
};
