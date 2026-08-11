/* eslint-disable @typescript-eslint/explicit-function-return-type */
/* eslint-disable no-lone-blocks */
/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable @typescript-eslint/no-unused-vars */
/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from "react";
import styles from "./Videocarousel.module.scss";
import type { IVideocarouselProps } from "./IVideocarouselProps";
import {
  Play24Regular,
  Pause24Regular,
  Speaker224Regular,
  SpeakerMute24Regular,
  FullScreenMaximize24Filled,
  FullScreenMinimize24Filled,
  ChevronRight24Filled,
  ChevronLeft24Filled,
  MoreVertical24Filled,
  Share24Filled,
  Heart24Filled,
  Heart24Regular,
  Play48Filled,
  Pause48Filled,
} from "@fluentui/react-icons";
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import "@pnp/sp/items";
import "@pnp/sp/lists";
import "@pnp/sp/webs";

//shardulandco
interface IVideoItem {
  id: string;
  title: string;
  videoUrl: string;
  created: string;
  description?: string;
}

export default class Videocarousel extends React.Component<
  IVideocarouselProps,
  {
    supportingDoc: any;
    currentVideoIndex: number;
    isPlaying: boolean;
    volume: number;
    isMuted: boolean;
    isFullscreen: boolean;
    currentTime: number;
    duration: number;
    isControlsVisible: boolean;
    isTransitioning: boolean;
    isLiked: boolean;
    showMoreOptions: boolean;
    showVolumeSlider: boolean;
    libraryName?: string;
    IVideoItem: IVideoItem[];

  }
> {
  private videoRef: React.RefObject<HTMLVideoElement>;
  private carouselInterval: number | null = null;
  private videoContainerRef: React.RefObject<HTMLDivElement>;
  private controlsTimeout: number | undefined;
  private progressInterval: number | undefined;
  private videoWrapperRef: React.RefObject<HTMLDivElement>;
  private _libraryName;
  private sp: any;

  constructor(props: IVideocarouselProps) {
    super(props);
    this.state = {
      currentVideoIndex: 0,
      isPlaying: false,
      volume: 0.7,
      isMuted: false,
      isFullscreen: false,
      currentTime: 0,
      duration: 0,
      isControlsVisible: true,
      isTransitioning: false,
      isLiked: false,
      showMoreOptions: false,
      showVolumeSlider: false,
      supportingDoc: [],
      IVideoItem: [],
    };
    this.videoRef = React.createRef();
    this.videoContainerRef = React.createRef();
    this.videoWrapperRef = React.createRef();
    const libraryObj = this.props.libraryName;
    this._libraryName = libraryObj?.title;
    this.sp = spfi().using(SPFx(this.props.context));
  }

//Toggles the liked state and briefly shows video controls.
  private toggleLike = (): void => {
    this.setState((prevState) => ({ isLiked: !prevState.isLiked }));
    this.showControlsTemporarily();
  };

//Toggles the visibility of more options and briefly displays video controls.
  private toggleMoreOptions = (): void => {
    this.setState((prevState) => ({
      showMoreOptions: !prevState.showMoreOptions,
    }));
    this.showControlsTemporarily();
  };

//Initializes the video carousel by loading videos, setting up auto-scroll, fullscreen/key listeners, and hiding controls after a delay
  public async componentDidMount(): Promise<void> {
    this._loadVideos();
    this.setupAutoScroll();
    document.addEventListener("fullscreenchange", this.handleFullscreenChange);
    document.addEventListener("keydown", this.handleKeyPress);
    this.hideControlsAfterDelay();

    if (!this._libraryName) {
      return;
    }
  }

//Handles updates to props or state by resetting auto-scroll, reloading progress tracking on video change, and restarting auto-scroll when video playback stops
  public componentDidUpdate(

    prevProps: IVideocarouselProps,
    prevState: { currentVideoIndex: number; isPlaying: boolean }
  ): void {
    if (
      prevProps.autoScroll !== this.props.autoScroll ||
      prevProps.scrollInterval !== this.props.scrollInterval ||
      prevProps.libraryName !== this.props.libraryName
    ) {
      this.clearAutoScroll();
      this.setupAutoScroll();
    }

    if (prevState.currentVideoIndex !== this.state.currentVideoIndex) {
      this.setupProgressTracking();
    }

    // Restart auto-scroll when video stops playing
    if (prevState.isPlaying && !this.state.isPlaying) {
      this.clearAutoScroll();
      if (!this.state.isPlaying) {
        this.setupAutoScroll();
      }
    }
  }


//Fetches video files from the selected SharePoint library, filters by video extensions, constructs video URLs, and updates the component state
  private async _loadVideos(): Promise<void> {

    if (!this._libraryName) {
      return;
    }
    
    try {
      const items = await this.sp.web.lists
        .getByTitle(this._libraryName)
        .items
        .select("Id", "Title", "FileLeafRef", "File/Length","FileRef","Created")
        .expand("File/Length")();

      const videoExtensions = /\.(mp4|webm|ogg)$/i;
      const fetchVideos = items
        .filter((item: any) => {
          const fileName = item.FileLeafRef;//hhh.mp4
          const isVideo = videoExtensions.test(fileName);
          return isVideo;
        })
        .map((item: any) => ({
          id: item.ID,
          title: item.Title || item.FileLeafRef,
          videoUrl: item.FileRef ? `${this.props.context.pageContext.web.absoluteUrl.split(this.props.context.pageContext.web.serverRelativeUrl)[0]}${item.FileRef}` : null,
          created: item.Created,
        }));

      this.setState({ IVideoItem: fetchVideos });

    } catch (error) {
      console.error("Error loading videos with PnPjs:", error);
    }
  }


//Cleans up event listeners, auto-scroll, progress tracking, and control timeout when the component unmounts
  public componentWillUnmount(): void {

    this.clearAutoScroll();
    document.removeEventListener(
      "fullscreenchange",
      this.handleFullscreenChange
    );
    document.removeEventListener("keydown", this.handleKeyPress);
    this.clearProgressTracking();
    this.clearControlsTimeout();


  }

  // In the component class, update the auto-scroll logic:
  private setupAutoScroll(): void {
    if (!this.props.autoScroll || this.state.IVideoItem.length <= 1) { // one video or none
      this.clearAutoScroll();
      return;
    }

    this.clearAutoScroll();

    this.carouselInterval = window.setInterval(() => {
      if (this.props.autoScroll && !this.state.isPlaying) {
        this.nextVideo();
      } else {
        console.log("Skipping auto-scroll: either auto-scroll is off or video is playing.");
      }
    }, this.props.scrollInterval * 1000);

  }

  // Update the volume control methods
  private toggleVolumeSlider = (): void => {
    this.setState((prevState) => ({
      showVolumeSlider: !prevState.showVolumeSlider,
    }));
    this.showControlsTemporarily();

    // Hide after 5 seconds
    if (!this.state.showVolumeSlider) {
      setTimeout(() => {
        this.setState({ showVolumeSlider: false });
      }, 5000);
    }
  };

  //Clears the auto-scroll interval if it is set.
  private clearAutoScroll(): void {
    // Clear the interval if it's set
    if (this.carouselInterval) {
      clearInterval(this.carouselInterval);
      this.carouselInterval = null;
    }
  }

//Sets up an interval to track and update the video's current time and duration
  private setupProgressTracking(): void {
    this.clearProgressTracking();
    this.progressInterval = window.setInterval(() => {
      if (this.videoRef.current) {
        this.setState({
          currentTime: this.videoRef.current.currentTime,
          duration: this.videoRef.current.duration || 0,
        });
      }
    }, 100);
  }

  //Clears the interval used for tracking video progress
  private clearProgressTracking(): void {
    if (this.progressInterval) {
      clearInterval(this.progressInterval);
      this.progressInterval = undefined;
    }
  }
//Clears the timeout used for hiding video controls after a delay
  private clearControlsTimeout(): void {
    if (this.controlsTimeout) {
      clearTimeout(this.controlsTimeout);
      this.controlsTimeout = undefined;
    }
  }

  //Handles transitioning to the next video, resets the video time, and restarts auto-scroll.
  private nextVideo(): void {
    // Clear existing interval before transitioning
    this.clearAutoScroll();

    this.setState(
      {
        isTransitioning: true,
        isPlaying: false,
      },
      () => {
        setTimeout(() => {
          this.setState(
            (prevState) => ({
              currentVideoIndex:
                (prevState.currentVideoIndex + 1) % this.state.IVideoItem.length,
              isTransitioning: false,
            }),
            () => {
              if (this.videoRef.current) {
                this.videoRef.current.currentTime = 0;
              }
              // Restart auto-scroll after transition
              this.setupAutoScroll();
            }
          );
        }, 300);
      }
    );
  }

//Handles transitioning to the previous video, resets the video time, and restarts auto-scroll.
  private prevVideo(): void {
    // Clear existing interval before transitioning
    this.clearAutoScroll();

    this.setState(
      {
        isTransitioning: true,
        isPlaying: false,
      },
      () => {
        setTimeout(() => {
          this.setState(
            (prevState) => ({
              currentVideoIndex:
                (prevState.currentVideoIndex - 1 + this.state.IVideoItem.length) %
                this.state.IVideoItem.length,
              isTransitioning: false,
            }),
            () => {
              if (this.videoRef.current) {
                this.videoRef.current.currentTime = 0;
              }
              // Restart auto-scroll after transition
              this.setupAutoScroll();
            }
          );
        }, 300);
      }
    );
  }

//Toggles play/pause for the video and clears auto-scroll when the video is played.
  private togglePlayPause(): void {
    if (this.videoRef.current) {
      if (this.state.isPlaying) {
        this.videoRef.current.pause();
      } else {
        this.videoRef.current.play();
        // When user plays video, clear the auto-scroll
        this.clearAutoScroll();
      }
      this.setState({ isPlaying: !this.state.isPlaying });
    }
    this.showControlsTemporarily();
  }

//Handles volume change for the video and updates the state for volume and mute status
  private handleVolumeChange = (
    e: React.ChangeEvent<HTMLInputElement>
  ): void => {
    const newVolume = parseFloat(e.target.value);
    if (this.videoRef.current) {
      this.videoRef.current.volume = newVolume;
    }
    this.setState({
      volume: newVolume,
      isMuted: newVolume === 0,
    });
    this.showControlsTemporarily();
  };

//Toggles the mute state of the video and updates the volume accordingly
  private toggleMute = (): void => {
    if (this.videoRef.current) {
      const newMutedState = !this.state.isMuted;
      this.videoRef.current.muted = newMutedState;
      this.setState({
        isMuted: newMutedState,
        volume: newMutedState ? 0 : this.state.volume || 0.7,
      });
    }
    this.showControlsTemporarily();
  };

//Handles video end event, automatically plays the next video if conditions are met, otherwise stops the playback.
  private handleVideoEnded = (): void => {
    if (
      (this.props.autoScroll || !this.state.isPlaying) &&
      this.state.IVideoItem.length > 1
    ) {
      this.nextVideo();
    } else {
      this.setState({ isPlaying: false });
    }
  };

//Toggles play/pause on video click and resets the auto-scroll timer.
  private handleVideoClick = (): void => {
    this.togglePlayPause();
    // Reset auto-scroll timer on click
    this.clearAutoScroll();
    this.setupAutoScroll();
  };

//Toggles fullscreen mode for the video container and temporarily shows controls
  private toggleFullscreen = (): void => {
    if (!this.videoContainerRef.current) return;

    if (!this.state.isFullscreen) {
      if (this.videoContainerRef.current.requestFullscreen) {
        this.videoContainerRef.current.requestFullscreen();
      } else if (
        (this.videoContainerRef.current as any).webkitRequestFullscreen
      ) {
        (this.videoContainerRef.current as any).webkitRequestFullscreen();
      } else if ((this.videoContainerRef.current as any).msRequestFullscreen) {
        (this.videoContainerRef.current as any).msRequestFullscreen();
      }
    } else {
      if (document.exitFullscreen) {
        document.exitFullscreen();
      } else if ((document as any).webkitExitFullscreen) {
        (document as any).webkitExitFullscreen();
      } else if ((document as any).msExitFullscreen) {
        (document as any).msExitFullscreen();
      }
    }
    this.showControlsTemporarily();
  };

//Handles fullscreen change events, updates state, and controls visibility of video controls.
  private handleFullscreenChange = (): void => {
    const isFullscreen = !!document.fullscreenElement;
    this.setState({
      isFullscreen,
      isControlsVisible: isFullscreen, // Show controls when entering fullscreen
    });
    if (isFullscreen) {
      this.hideControlsAfterDelay(); // Start the hide timer
    }
  };
//Handles time change events, updates video playback position and current time state.
  private handleTimeChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const newTime = parseFloat(e.target.value);
    if (this.videoRef.current) {
      this.videoRef.current.currentTime = newTime;
    }
    this.setState({ currentTime: newTime });
    this.showControlsTemporarily();
  };

//Formats a given time in seconds into a "minutes:seconds" string format
  private formatTime = (timeInSeconds: number): string => {
    const minutes = Math.floor(timeInSeconds / 60);
    const seconds = Math.floor(timeInSeconds % 60);
    return `${minutes}:${seconds < 10 ? "0" : ""}${seconds}`;
  };

//Displays the video controls temporarily and hides them after a delay
  private showControlsTemporarily = (): void => {
    this.setState({ isControlsVisible: true });
    this.hideControlsAfterDelay();
  };

//Hides video controls after a 3-second delay if the video is playing and not transitioning
  private hideControlsAfterDelay = (): void => {
    this.clearControlsTimeout();
    this.controlsTimeout = window.setTimeout(() => {
      if (this.state.isPlaying && !this.state.isTransitioning) {
        this.setState({ isControlsVisible: false }); // Always hide controls after timeout
      }
    }, 3000);
  };


//Shows video controls when the mouse moves in fullscreen mode, then hides them after a delay.
  private handleMouseMove = (): void => {
    if (this.state.isFullscreen) {
      this.setState({ isControlsVisible: true });
      this.hideControlsAfterDelay();
    }
  };


//Pauses auto-scroll when the user hovers over the video.
  private handleMouseEnter = (): void => {
    this.clearAutoScroll(); // Pause auto-scroll when user hovers
  };

  //Resumes auto-scroll when the mouse leaves, but only if the video is paused
  private handleMouseLeave = (): void => {
    if (!this.state.isPlaying) {
      this.setupAutoScroll(); // Resume auto-scroll when mouse leaves (if paused)
    }
  };

  //Pauses auto-scroll and shows controls temporarily when touch starts
  private handleTouchStart = (): void => {
    this.clearAutoScroll();
    this.showControlsTemporarily();
  };


//Resumes auto-scroll when touch ends, but only if the video is paused.
  private handleTouchEnd = (): void => {
    if (!this.state.isPlaying) {
      this.setupAutoScroll();
    }
  };


//Handles key press events for video controls in fullscreen mode, including play/pause, seeking, volume adjustment, mute, and fullscreen toggle
  private handleKeyPress = (e: KeyboardEvent): void => {
    if (!this.state.isFullscreen) return;

    switch (e.key) {
      case " ":
        e.preventDefault();
        this.togglePlayPause();
        break;
      case "ArrowRight":
        e.preventDefault();
        this.seekRelative(5);
        break;
      case "ArrowLeft":
        e.preventDefault();
        this.seekRelative(-5);
        break;
      case "ArrowUp":
        e.preventDefault();
        this.adjustVolume(0.1);
        break;
      case "ArrowDown":
        e.preventDefault();
        this.adjustVolume(-0.1);
        break;
      case "m":
        e.preventDefault();
        this.toggleMute();
        break;
      case "f":
      case "Escape":
        e.preventDefault();
        this.toggleFullscreen();
        break;
      default:
        break;
    }
  };


//Seeks the video forward or backward by a specified number of seconds, ensuring it stays within the valid time range
  private seekRelative = (seconds: number): void => {
    if (this.videoRef.current) {
      const newTime = Math.min(
        Math.max(this.videoRef.current.currentTime + seconds, 0),
        this.state.duration
      );
      this.videoRef.current.currentTime = newTime;
      this.setState({ currentTime: newTime });
    }
    this.showControlsTemporarily();
  };


//Adjusts the video volume by a specified delta, ensuring it stays within the range of 0 to 1, and updates the mute state accordingly.
  private adjustVolume = (delta: number): void => {
    const newVolume = Math.min(Math.max(this.state.volume + delta, 0), 1);
    if (this.videoRef.current) {
      this.videoRef.current.volume = newVolume;
    }
    this.setState({
      volume: newVolume,
      isMuted: newVolume === 0,
    });
    this.showControlsTemporarily();
  };




  public render(): React.ReactElement<IVideocarouselProps> {
    const { hasTeamsContext, selectedLibraryTitle, } = this.props;

    const {
      currentVideoIndex,
      isPlaying,
      volume,
      isMuted,
      isFullscreen,
      currentTime,
      duration,
      isControlsVisible,
      isTransitioning,
      isLiked,
      showMoreOptions,
      showVolumeSlider,
    } = this.state;

    const currentVideo = this.state.IVideoItem[currentVideoIndex];
    const progressPercentage = duration ? (currentTime / duration) * 100 : 0;

    return (
      <section
        className={`${styles.videocarousel} ${hasTeamsContext ? styles.teams : ""
          } ${isFullscreen ? styles.fullscreen : ""}`}
      >
        {this.state.IVideoItem.length > 0 ? (
          <div
            className={styles.videoContainer}
            ref={this.videoContainerRef}
            onMouseMove={this.handleMouseMove}
            onMouseEnter={this.handleMouseEnter}
            onMouseLeave={this.handleMouseLeave}
            onTouchStart={this.handleTouchStart}
            onTouchEnd={this.handleTouchEnd}
          >
            <div
              className={`${styles.videoWrapper} ${isTransitioning ? styles.transitioning : ""
                }`}
              ref={this.videoWrapperRef}
            >
              <video
                ref={this.videoRef}
                className={styles.videoPlayer}
                src={currentVideo.videoUrl}
                onClick={this.handleVideoClick}
                onEnded={this.handleVideoEnded}
                controls={false}
                muted={isMuted}
                onPlay={() => this.setState({ isPlaying: true })}
                onPause={() => this.setState({ isPlaying: false })}
                onLoadedMetadata={() => {
                  if (this.videoRef.current) {
                    this.setState({
                      duration: this.videoRef.current.duration,
                      currentTime: this.videoRef.current.currentTime,
                    });
                  }
                  this.setupProgressTracking();
                }}
              />


              {/* Center Play Button */}
              <button
                className={`${styles.centerPlayButton} ${!isPlaying ? styles.visible : ""
                  }`}
                onClick={() => this.togglePlayPause()}
                aria-label={isPlaying ? "Pause" : "Play"}
              >
                {isPlaying ? (
                  <Pause48Filled className={styles.playPauseIcon} />
                ) : (
                  <Play48Filled className={styles.playPauseIcon} />
                )}
              </button>

              {/* Carousel Navigation Buttons */}
              {this.state.IVideoItem.length > 1 && (
                <>
                  <button
                    className={`${styles.carouselNavButton} ${styles.prevButton}`}
                    onClick={() => this.prevVideo()}
                    aria-label="Previous video"
                  >
                    <ChevronLeft24Filled className={styles.navIcon} />
                  </button>

                  <button
                    className={`${styles.carouselNavButton} ${styles.nextButton}`}
                    onClick={() => this.nextVideo()}
                    aria-label="Next video"
                  >
                    <ChevronRight24Filled className={styles.navIcon} />
                  </button>
                </>
              )}

              {/* Bottom Controls */}
              <div
                className={`${styles.videoControls} ${isControlsVisible ? styles.visible : ""
                  }`}
              >
                <div className={styles.progressBarContainer}>
                  <div className={styles.timeDisplay}>
                    {this.formatTime(currentTime)}
                  </div>
                  <input
                    type="range"
                    min="0"
                    max={duration || 100}
                    value={currentTime}
                    onChange={this.handleTimeChange}
                    className={styles.progressBar}
                    style={
                      {
                        "--progress": `${progressPercentage}%`,
                      } as React.CSSProperties
                    }
                  />
                  <div className={styles.timeDisplay}>
                    {this.formatTime(duration)}
                  </div>
                </div>

                <div className={styles.controlsRow}>
                  <div className={styles.leftControls}>
                    <button
                      className={styles.controlButton}
                      onClick={() => this.togglePlayPause()}
                      aria-label={isPlaying ? "Pause" : "Play"}
                    >
                      {isPlaying ? (
                        <Pause24Regular className={styles.controlIcon} />
                      ) : (
                        <Play24Regular className={styles.controlIcon} />
                      )}
                    </button>

                    <div className={styles.volumeControls}>
                      <button
                        className={styles.controlButton}
                        onClick={this.toggleVolumeSlider}
                        aria-label={isMuted ? "Unmute" : "Mute"}
                      >
                        {isMuted ? (
                          <SpeakerMute24Regular className={styles.controlIcon} />
                        ) : (
                          <Speaker224Regular className={styles.controlIcon} />
                        )}
                      </button>
                      {showVolumeSlider && (
                        <div className={styles.verticalVolumeSlider}>
                          <div className={styles.volumeSliderWrapper}>
                            <input
                              type="range"
                              min="0"
                              max="1"
                              step="0.01"
                              value={volume}
                              onChange={this.handleVolumeChange}
                              className={styles.volumeSlider}
                              style={{ '--volume': `${volume * 100}%` } as React.CSSProperties}
                            />
                          </div>
                        </div>
                      )}
                    </div>
                  </div>

                  <div className={styles.centerControls}>
                    <span className={styles.libraryTitle}>
                      {selectedLibraryTitle}
                    </span>
                    <span className={styles.videoCounter}>
                      {currentVideoIndex + 1} / {this.state.IVideoItem.length}
                    </span>
                  </div>

                  <div className={styles.rightControls}>
                    <button
                      className={styles.controlButton}
                      onClick={this.toggleLike}
                      aria-label={isLiked ? "Unlike" : "Like"}
                    >
                      {isLiked ? (
                        <Heart24Filled
                          className={`${styles.controlIcon} ${styles.liked}`}
                        />
                      ) : (
                        <Heart24Regular className={styles.controlIcon} />
                      )}
                    </button>

                    <button
                      className={styles.controlButton}
                      onClick={() => { }}
                      aria-label="Share"
                    >
                      <Share24Filled className={styles.controlIcon} />
                    </button>

                    <div className={styles.moreOptionsContainer}>
                      <button
                        className={styles.controlButton}
                        onClick={this.toggleMoreOptions}
                        aria-label="More options"
                      >
                        <MoreVertical24Filled className={styles.controlIcon} />
                      </button>
                      {showMoreOptions && (
                        <div className={styles.moreOptionsMenu}>
                          <button>Download</button>
                          <button>Report</button>
                          <button>Add to playlist</button>
                        </div>
                      )}
                    </div>
                    <button
                      className={styles.controlButton}
                      onClick={this.toggleFullscreen}
                      aria-label={
                        isFullscreen ? "Exit fullscreen" : "Enter fullscreen"
                      }
                    >
                      {isFullscreen ? (
                        <FullScreenMinimize24Filled
                          className={styles.controlIcon}
                        />
                      ) : (
                        <FullScreenMaximize24Filled
                          className={styles.controlIcon}
                        />
                      )}
                    </button>
                  </div>
                </div>
              </div>

              <div
                className={`${styles.videoInfo} ${isControlsVisible ? styles.visible : ""
                  }`}
              >
                <h3>{currentVideo.title}</h3>
                {currentVideo.description && (
                  <p className={styles.videoDescription}>
                    {currentVideo.description}
                  </p>
                )}
              </div>
            </div>
          </div>
        ) : (
          <div className={styles.noVideos}>
            <div className={styles.noVideosIcon}>
              <Play24Regular />
            </div>
            <p>No videos found in the selected library.</p>
          </div>
        )}
      </section>
    );
  }
}
