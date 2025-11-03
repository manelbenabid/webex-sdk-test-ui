import { Component } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { environment } from '../environments/environment';

@Component({
  selector: 'webex-meeting',
  template: `
    <div class="meeting-container">
      <button (click)="startMeeting()">Start Embedded Meeting</button>

      <div class="video-container">
        <video id="self-view" autoplay muted playsinline></video>
        <video id="remote-view-video" autoplay playsinline></video>
        <audio id="remote-view-audio" autoplay></audio>
      </div>

      <button (click)="endMeeting()">Hang Up</button>
    </div>
  `,
  styles: [`
    .meeting-container { display:flex; flex-direction:column; gap:16px; align-items:center; margin-top:20px; }
    .video-container { display:flex; gap:10px; }
    video { width:320px; height:240px; background:black; border-radius:8px; }
  `]
})
export class WebexMeetingComponent {

  private apiBase = environment.serviceApiBaseUrl;
  private webex: any;
  private currentMeeting: any;

  constructor(private http: HttpClient) {}

  async startMeeting() {
    try {
      console.log("STEP 1 — Creating meeting (service token, backend)…");

      const meetingResp: any = await this.http.post(
        `${this.apiBase}/api/meetings`, {}
      ).toPromise();

      console.log("Meeting created:", meetingResp);

      const meetingId = meetingResp?.id;
      const meetingPassword = meetingResp?.password;
      const sipAddress = meetingResp?.sipAddress;

      if (!meetingId || !meetingPassword) {
        console.error("Missing required fields:", meetingResp);
        throw new Error("Backend did not return meetingId or password");
      }

      console.log("STEP 2 — Calling /meetings/join (backend)…");

      const joinResp: any = await this.http.post(
        `${this.apiBase}/api/meetings/join`,
        { meetingId, password: meetingPassword }
      ).toPromise();

      console.log("Join response:", joinResp);

      console.log("STEP 3 — Generating guest token (backend)…");

      const guestTokenResp: any = await this.http.post(
        `${this.apiBase}/api/guests/token`,
        {
          subject: "FrontendGuestUser",
          displayName: "Guest User"
        }
      ).toPromise();

      const guestJwt =
        guestTokenResp?.accessToken ||
        guestTokenResp?.guestJwt ||
        guestTokenResp?.token;

      if (!guestJwt) {
        console.error("Guest token response:", guestTokenResp);
        throw new Error("No guest JWT returned by backend.");
      }

      console.log("Guest JWT acquired:", guestJwt.substring(0, 20), "...");

      console.log("STEP 4 — Initializing Webex SDK with GUEST JWT…");

      this.webex = (window as any).Webex.init({
        credentials: { access_token: guestJwt },
        logger: { level: 'debug' }
      });

      await new Promise<void>((resolve) => {
        this.webex.once("ready", () => {
          console.log("✅ Webex SDK Ready (guest auth)");
          resolve();
        });
      });

      console.log("Registering guest device…");
      await this.webex.meetings.register();
      console.log(" Guest registered with Webex meetings service.");

      console.log("STEP 5 — Creating meeting object in SDK…");

      const destination =
        sipAddress ||
        meetingResp?.meetingNumber ||
        meetingId;

      console.log("Meeting destination:", destination);

      const meeting = await this.webex.meetings.create(destination);    

      this.currentMeeting = meeting;

      this.bindMeetingEvents(meeting);

      console.log("Joining meeting with media…");

      await this.joinMeeting(meeting, meetingPassword);

      console.log(" Successfully joined embedded meeting.");

    } catch (err) {
      console.error("Meeting start FAILED:", err);
      alert("Meeting failed. Check console.");
    }
  }

  private bindMeetingEvents(meeting: any) {
    meeting.on("error", (err: any) => console.error("Meeting error:", err));

    meeting.on("media:ready", (media: any) => {
      if (media.type === "remoteVideo")
        (document.getElementById("remote-view-video") as HTMLVideoElement).srcObject = media.stream;

      if (media.type === "remoteAudio")
        (document.getElementById("remote-view-audio") as HTMLAudioElement).srcObject = media.stream;
    });

    meeting.on("media:stopped", (media: any) => {
      if (media.type === "remoteVideo")
        (document.getElementById("remote-view-video") as HTMLVideoElement).srcObject = null;

      if (media.type === "remoteAudio")
        (document.getElementById("remote-view-audio") as HTMLAudioElement).srcObject = null;
    });
  }

  private async joinMeeting(meeting: any, meetingPassword?: string) {
    const micStream = await this.webex.meetings.mediaHelpers.createMicrophoneStream({
      echoCancellation: true,
      noiseSuppression: true
    });

    const camStream = await this.webex.meetings.mediaHelpers.createCameraStream({
      width: 640,
      height: 480
    });

    (document.getElementById("self-view") as HTMLVideoElement).srcObject =
      camStream.outputStream;

    const meetingOptions = {
      mediaOptions: {
        allowMediaInLobby: true,
        shareAudioEnabled: true,
        shareVideoEnabled: true,
        localStreams:{
          camera:camStream,
          microphone: micStream
        },      
      },
    };

    if (meetingPassword) {
    console.log("Verifying meeting password...");
    await meeting.verifyPassword(meetingPassword);
  }

    await meeting.joinWithMedia(meetingOptions);
  }

  endMeeting() {
    if (this.currentMeeting) {
      this.currentMeeting.leave();
    }
    window.location.reload();
  }
}
