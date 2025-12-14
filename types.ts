
export interface StoryboardScene {
  course_script: string;
  storyboard_script: string;
}

export interface VideoSession {
  video_title: string;
  scenes: StoryboardScene[];
}
