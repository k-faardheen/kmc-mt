import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName,
} from "@microsoft/sp-application-base";

/** A Custom Action which can be run during execution of a Client Side Application */
export default class HeaderApplicationCustomizer extends BaseApplicationCustomizer<{}> {
  private _topPlaceholder: PlaceholderContent | undefined;

  public onInit(): Promise<void> {
    const head: any = document.getElementsByTagName("head")[0];

    // Load Bootstrap CSS
    const bootstrap = document.createElement("style");
    bootstrap.innerText = require("./assets/css/bootstrap.min.css");
    head.appendChild(bootstrap);

    // Load Style CSS
    const style = document.createElement("style");
    style.innerText = require("./assets/css/style.css");
    head.appendChild(style);

    // Load Font Awesome CSS
    const fontAwesome = document.createElement("style");
    fontAwesome.innerText = require("./assets/css/font-awesome.css");
    head.appendChild(fontAwesome);

    // Load Owl Carousel CSS
    const owlCarousel = document.createElement("style");
    owlCarousel.innerText = require("./assets/css/owl.carousel.min.css");
    head.appendChild(owlCarousel);

    // Load Owl Theme CSS
    const owlTheme = document.createElement("style");
    owlTheme.innerText = require("./assets/css/owl.theme.default.min.css");
    head.appendChild(owlTheme);

    // Load Animate CSS
    const animate = document.createElement("style");
    animate.innerText = require("./assets/css/animate.css");
    head.appendChild(animate);

    // Load Google Fonts
    const robotoFont = document.createElement("link");
    robotoFont.rel = "stylesheet";
    robotoFont.href =
      "https://fonts.googleapis.com/css?family=Roboto:100,300,400,500,700,900";
    head.appendChild(robotoFont);

    const openSansFont = document.createElement("link");
    openSansFont.rel = "stylesheet";
    openSansFont.href =
      "https://fonts.googleapis.com/css?family=Open+Sans:400,600,700,800";
    head.appendChild(openSansFont);

    this.context.placeholderProvider.changedEvent.add(
      this,
      this._renderPlaceHolders
    );
    return Promise.resolve();
  }

  private _renderPlaceHolders(): void {
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );

      if (!this._topPlaceholder) {
        console.error("The expected placeholder (Top) was not found.");
        return;
      }

      if (this._topPlaceholder.domElement) {
        this._topPlaceholder.domElement.innerHTML = `
        <header id="mainHeader">
        <div class="container no-padding">
            <div class="col-md-5 col-sm-5 col-xs-12 no-padding">
                <div class="logo_section">
                    <h1><a href="">KNOWLEDGE MANAGEMENT CENTRE</a></h1>
                </div>
            </div>
            <div class="col-md-7 col-sm-7 col-xs-12 no-padding">
                <div class="top_main_menu">
                    <nav class="navbar navbar-inverse">
                  <div class="container-fluid">
                    <div class="navbar-header">
                      <button type="button" class="navbar-toggle" data-toggle="collapse" data-target="#myNavbar">
                        <span class="icon-bar"></span>
                        <span class="icon-bar"></span>
                        <span class="icon-bar"></span>                        
                      </button>
                    </div>
                    <div class="collapse navbar-collapse" id="myNavbar">
                      <ul class="nav navbar-nav main_menu">
                        <li><a class="menu-border" href="mobile.html">my.t mobile</a></li>              
                        <li><a class="menu-border" href="home.html">my.t home</a></li>
                        <li><a class="menu-border" href="business.html">my.t business</a></li>
                        <li><a class="menu-border" href="money.html">my.t money</a></li>
                        <li><a class="menu-border" href="csl.html">CSL</a></li>
                        <li class="dropdown"><a class="menu-border dropdown-toggle" data-toggle="dropdown" href="other.html">Others</a>
                            <ul class="dropdown-menu">
                              <li><a href="#">Page 1-1</a></li>
                              <li><a href="#">Page 1-2</a></li>
                              <li><a href="#">Page 1-3</a></li>
                            </ul>
                        </li>
<!--                        <li><a class="menu-border" href="quick_links.html">Quick Links</a></li>-->
                      </ul>
                    </div>
                  </div>
                </nav>
                </div>
            </div>
        </div>
    </header>`;
      }
    }
  }

  private _onDispose(): void {}
}
