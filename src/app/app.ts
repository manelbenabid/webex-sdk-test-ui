import { Component } from '@angular/core';
import { CommonModule } from '@angular/common';
import { WebexMeetingComponent } from './webex-meeting.component';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [CommonModule, WebexMeetingComponent],
  template: `<webex-meeting></webex-meeting>`
})
export class AppComponent {}
