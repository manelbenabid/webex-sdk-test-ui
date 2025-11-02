import { Routes } from '@angular/router';

export const APP_ROUTES: Routes = [
  // Load your WebexMeetingComponent at the root path
  {
    path: '',
    loadComponent: () =>
      import('./webex-meeting.component').then((m) => m.WebexMeetingComponent)
  },

  // Catch-all redirect
  { path: '**', redirectTo: '' }
];
