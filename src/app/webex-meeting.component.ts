// src/app/webex-meeting.component.ts
import { Component, ElementRef, ViewChild } from '@angular/core';
import { CommonModule } from '@angular/common';
import { HttpClient } from '@angular/common/http';
import { environment } from '../environments/environment';

@Component({
  selector: 'webex-meeting',
  standalone: true,
  imports: [CommonModule],
  template: `
    <div class="meeting-container">
      <button (click)="startMeeting()">Start Embedded Meeting</button>

      <div class="video-container" *ngIf="meetingActive">
        <video #selfView id="self-view" autoplay muted playsinline></video>
        <video id="remote-view-video" autoplay playsinline></video>
        <audio id="remote-view-audio" autoplay></audio>
      </div>

      <div *ngIf="meetingActive" class="controls">
        <button (click)="toggleMute()">{{ micMuted ? 'Unmute' : 'Mute' }}</button>
        <button (click)="toggleVideo()">{{ camMuted ? 'Start Video' : 'Stop Video' }}</button>
        <button (click)="endMeeting()">Hang Up</button>
      </div>
    </div>
  `,
  styles: [`
    .meeting-container { display:flex; flex-direction:column; gap:12px; align-items:center; margin-top:20px; font-family: system-ui, Arial; }
    .controls-row { display:flex; gap:8px; }
    .video-container { display:flex; gap:16px; }
    .video-column { display:flex; flex-direction:column; gap:8px; align-items:center; }
    video { width:360px; height:270px; background:black; border-radius:8px; }
    .small-controls { display:flex; gap:6px; margin-top:6px; }
    .status { color:#666; font-size:13px; margin-top:4px; }
    button { padding:8px 12px; border-radius:6px; border:1px solid #ccc; background:#fff; cursor:pointer; }
    button[disabled] { opacity:.5; cursor:not-allowed; }
  `]
})
export class WebexMeetingComponent {
  @ViewChild('selfView') selfViewRef!: ElementRef<HTMLVideoElement>;
  @ViewChild('remoteVideo', { static: true }) remoteVideoRef!: ElementRef<HTMLVideoElement>;
  @ViewChild('remoteAudio', { static: true }) remoteAudioRef!: ElementRef<HTMLAudioElement>;

  private apiBase = environment.serviceApiBaseUrl;
  private webex: any;
  private meeting: any;

  isInMeeting = false;
  isStarting = false;

  // local streams / states
  private localMicStream: any = undefined;
  private localCamStream: any = undefined;
  micMuted = false;
  camMuted = false;
  meetingActive = false;

  constructor(private http: HttpClient) {}

  /********************************************************************
   * High-level flow: create meeting (backend) -> join via guest JWT ->
   * create media streams -> joinWithMedia -> hook events
   ********************************************************************/
  async startMeeting() {
    if (this.isInMeeting || this.isStarting) return;
    this.isStarting = true;

    try {
      console.log('STEP 1 — Creating meeting (service token, backend)…');
      const meetingResp: any = await this.http.post(`${this.apiBase}/api/meetings`, {}).toPromise();
      console.log('Meeting created:', meetingResp);

      const meetingId = meetingResp?.id;
      const meetingPassword = meetingResp?.password;
      const sipAddress = meetingResp?.sipAddress;

      // Construct a guest join URL
      const joinUrl = meetingResp?.webLink || `https://web.webex.com/meet/${meetingId}`;


      // Print the URL for testing (open it in another browser or incognito window)
      console.log("Guest join link (open in another browser):", joinUrl);
      console.log("Meeting Password:", meetingPassword);



      if (!meetingId || !meetingPassword) {
        console.error('Missing required fields:', meetingResp);
        throw new Error('Backend did not return meetingId or password');
      }

      console.log('STEP 2 — Calling /meetings/join (backend)…');
      const joinResp: any = await this.http.post(`${this.apiBase}/api/meetings/join`, { meetingId, password: meetingPassword }).toPromise();
      console.log('Join response:', joinResp);

      console.log('STEP 3 — Generating guest token (backend)…');
      const guestTokenResp: any = await this.http.post(`${this.apiBase}/api/guests/token`, { subject: 'FrontendGuestUser', displayName: 'Guest User' }).toPromise();

      const guestJwt = guestTokenResp?.accessToken || guestTokenResp?.guestJwt || guestTokenResp?.token;
      if (!guestJwt) {
        console.error('Guest token response:', guestTokenResp);
        throw new Error('No guest JWT returned by backend.');
      }
      console.log('Guest JWT acquired:', guestJwt.substring(0, 20), '...');

      console.log('STEP 4 — Initializing Webex SDK with GUEST JWT…');
      this.webex = (window as any).Webex.init({ credentials: { access_token: guestJwt }, logger: { level: 'debug' } });

      await new Promise<void>((resolve) => {
        this.webex.once('ready', () => {
          console.log('✅ Webex SDK Ready (guest auth)');
          resolve();
        });
      });

      console.log('Registering guest device…');
      await this.webex.meetings.register();
      console.log('✅ Guest registered with Webex meetings service.');

      console.log('STEP 5 — Creating meeting object in SDK…');
      const destination = sipAddress || meetingResp?.meetingNumber || meetingId;
      console.log('Meeting destination:', destination);

      // create an SDK meeting object (this does not join yet)
      this.meeting = await this.webex.meetings.create(destination);
      this.bindMeetingEvents(this.meeting);

      // prepare local media (create streams but do not publish until joinWithMedia)
      await this.prepareLocalMedia();

      console.log('Joining meeting with media…');

      // joinWithMedia expects mediaOptions. Use allowMediaInLobby = true (your previous code).
      const mediaOptions = {
        allowMediaInLobby: true,
        localStreams: {
          microphone: this.localMicStream,
          camera: this.localCamStream
        }
      };

      // If meeting requires password verification on SDK side, pass it (you earlier verified password)
      if (meetingPassword && typeof this.meeting.verifyPassword === 'function' && this.meeting.passwordStatus === 'REQUIRED') {
        try {
          console.log('Verifying meeting password via SDK...');
          await this.meeting.verifyPassword(meetingPassword);
        } catch (pwErr) {
          console.warn('Password verify failed in SDK (maybe backend already handled it). Continue if backend returned join result.', pwErr);
        }
      }

      await this.meeting.joinWithMedia({ mediaOptions });
      this.isInMeeting = true;
      this.meetingActive = true;

      console.log('Successfully joined embedded meeting.');
    } catch (err) {
      console.error('Meeting start FAILED:', err);
      alert('Meeting failed. Check console.');
      // cleanup partially created streams/meeting
      this.cleanLocalStreams();
      this.meeting = undefined;
      this.isInMeeting = false;
    } finally {
      this.isStarting = false;
    }
  }

  private bindMeetingEvents(meeting: any) {
    // error logging
    meeting.on('error', (err: any) => console.error('Meeting error:', err));

    // media:ready - attach remote streams to proper HTML elements safely
    meeting.on("media:ready", (media: any) => {
  if (media.type === "remoteVideo") {
    console.log("🎥 Remote video stream received.");
    this.attachStreamToElement("remote-view-video", media.stream);
  }

  if (media.type === "remoteAudio") {
    console.log("🔊 Remote audio stream received.");
    const audioEl = document.getElementById("remote-view-audio") as HTMLAudioElement | null;
    if (audioEl) audioEl.srcObject = media.stream;
  }
});


    // media:stopped - detach
    meeting.on('media:stopped', (media: any) => {
      try {
        if (media.type === 'remoteVideo' && this.remoteVideoRef?.nativeElement) {
          this.remoteVideoRef.nativeElement.srcObject = null;
        }
        if (media.type === 'remoteAudio' && this.remoteAudioRef?.nativeElement) {
          this.remoteAudioRef.nativeElement.srcObject = null;
        }
      } catch (e) {
        console.warn('Failed to detach remote media safely', e);
      }
    });
  }

  /**
   * Prepare the local microphone & camera streams ahead of joinWithMedia.
   * Creates streams via webex.meetings.mediaHelpers.* and wires the self-view element.
   */
  private async prepareLocalMedia() {
  try {
    // Wait for the Angular view to initialize the <video>
    await new Promise(res => setTimeout(res, 500));

    if (!this.selfViewRef) {
      console.warn('⚠️ Self-view element still not available after delay.');
      return;
    }

    // Create streams
    this.localMicStream = await this.webex.meetings.mediaHelpers.createMicrophoneStream({
      echoCancellation: true,
      noiseSuppression: true
    });

    this.localCamStream = await this.webex.meetings.mediaHelpers.createCameraStream({
      width: 640,
      height: 480
    });

    // Attach stream to <video>
    const selfVideoEl = this.selfViewRef.nativeElement;
    selfVideoEl.srcObject = this.localCamStream.outputStream;

    const playPromise = selfVideoEl.play();
    if (playPromise) {
      playPromise.catch(() =>
        console.warn('Autoplay blocked; waiting for user gesture...')
      );
    }

    console.log('✅ Local camera stream attached to self view.');

  } catch (err) {
    console.error('prepareLocalMedia failed:', err);
  }
}



  /***********************
   * Controls: Mute/Video
   ***********************/
  async toggleMute() {
    if (!this.meeting || !this.isInMeeting) {
      console.warn('toggleMute: not in meeting');
      return;
    }

    try {
      // If we have a microphone stream object, use setUserMuted API (preferred)
      if (this.localMicStream && typeof this.localMicStream.setUserMuted === 'function') {
        const newVal = !this.localMicStream.userMuted;
        await this.localMicStream.setUserMuted(newVal);
        this.micMuted = !!newVal;
        console.log(`Microphone userMuted -> ${this.micMuted}`);
        return;
      }

      // Otherwise, create microphone stream and publish it (unmute)
      if (!this.localMicStream) {
        this.localMicStream = await this.webex.meetings.mediaHelpers.createMicrophoneStream({ echoCancellation: true, noiseSuppression: true });
        await this.meeting.publishStreams({ microphone: this.localMicStream });
        this.micMuted = false;
        console.log('Created & published microphone stream (unmuted).');
        return;
      }

      console.warn('toggleMute: microphone not controllable by setUserMuted and already exists.');
    } catch (err) {
      console.error('Failed to toggle mute:', err);
    }
  }

  async toggleVideo() {
    if (!this.meeting || !this.isInMeeting) {
      console.warn('toggleVideo: not in meeting');
      return;
    }

    try {
      // If camera stream exists and SDK exposes setUserMuted => toggle
      if (this.localCamStream && typeof this.localCamStream.setUserMuted === 'function') {
        const newVal = !this.localCamStream.userMuted;
        await this.localCamStream.setUserMuted(newVal);
        this.camMuted = !!newVal;
        console.log(`Camera userMuted -> ${this.camMuted}`);
        return;
      }

      // If cam exists but no setUserMuted, we can stop the stream to "turn off" and unpublish:
      if (this.localCamStream && typeof this.localCamStream.stop === 'function') {
        // stopping localCamStream will unpublish automatically for some SDK versions, otherwise unpublishStreams can be used
        this.localCamStream.stop();
        this.localCamStream = undefined;
        if (this.selfViewRef?.nativeElement) this.selfViewRef.nativeElement.srcObject = null;
        this.camMuted = true;
        console.log('Stopped local camera stream (camMuted=true)');
        return;
      }

      // If no camera stream -> start camera & publish
      if (!this.localCamStream) {
        this.localCamStream = await this.webex.meetings.mediaHelpers.createCameraStream({ width: 640, height: 480 });
        if (this.selfViewRef && this.selfViewRef.nativeElement) {
          this.selfViewRef.nativeElement.srcObject = this.localCamStream.outputStream;
        }
        await this.meeting.publishStreams({ camera: this.localCamStream });
        this.camMuted = false;
        console.log('Created & published camera stream (camMuted=false)');
        return;
      }
    } catch (err) {
      console.error('Failed to toggle video:', err);
    }
  }

  private attachStreamToElement(elementId: string, stream: MediaStream) {
  const videoEl = document.getElementById(elementId) as HTMLVideoElement | null;

  if (!videoEl) {
    console.warn(` Video element ${elementId} not yet available. Retrying in 500ms…`);
    setTimeout(() => this.attachStreamToElement(elementId, stream), 500);
    return;
  }

  videoEl.srcObject = stream;
  videoEl.play().catch(err => console.warn("Video play() failed:", err));
  console.log(` Stream attached to ${elementId}`);
}


  /***********************
   * End / Cleanup
   ***********************/
  endMeeting() {
    if (this.meeting) {
      try {
        // try graceful leave
        this.meeting.leave();
      } catch (e) {
        console.warn('Leave failed', e);
      }
    }
    // cleanup local streams & UI state
    this.cleanLocalStreams();
    this.meeting = undefined;
    this.isInMeeting = false;

    // optional: reload to return to known state - kept out to avoid aggressive reloads.
    // window.location.reload();
  }

  private cleanLocalStreams() {
    try {
      if (this.localCamStream && typeof this.localCamStream.stop === 'function') {
        this.localCamStream.stop();
      }
      if (this.localMicStream && typeof this.localMicStream.stop === 'function') {
        this.localMicStream.stop();
      }
    } catch (e) {
      console.warn('Error cleaning local streams', e);
    } finally {
      if (this.selfViewRef?.nativeElement) this.selfViewRef.nativeElement.srcObject = null;
      if (this.remoteVideoRef?.nativeElement) this.remoteVideoRef.nativeElement.srcObject = null;
      if (this.remoteAudioRef?.nativeElement) this.remoteAudioRef.nativeElement.srcObject = null;

      this.localCamStream = undefined;
      this.localMicStream = undefined;
      this.micMuted = false;
      this.camMuted = false;
      this.meetingActive = false;

    }
  }
}
