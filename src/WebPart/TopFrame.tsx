import * as React from 'react';
import styles from './TopFrame.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IWebPartProps } from './IWebPartProps';
import { Utils } from './Utils';
import { ErrorPlaceholder } from './components/ErrorPlaceholder';
import { Breadcrumb, IBreadcrumbItem, IStackTokens, MessageBar, MessageBarType, Spinner, SpinnerSize, Stack, ThemeProvider } from '@fluentui/react';
import * as strings from 'WebPartStrings';
import useSize from "./GetWindowSizes";

interface ITopFrameProps extends IWebPartProps {
  context: WebPartContext;
  isReadOnly: boolean;
}

const sleep = async (ms: number) => await new Promise(r => setTimeout(r, ms));

export function TopFrame(props: ITopFrameProps) {

  const refContainer = React.useRef<HTMLDivElement>(null);
  
  const refUrl = React.useRef('');

  const refSession = React.useRef<OfficeExtension.EmbeddedSession>(null);

  const refDefaultPageName = React.useRef({});

  const windowSize = useSize();

  // this needs useState, useRef is not sufficient (for the case the auto-zoom-factor is not enabled)
  const [maxZoomDynamic, setMaxZoomDynamic] = React.useState(-1);


  const getVisioLink = async (args: Visio.SelectionChangedEventArgs) => {
    return await Visio.run(refSession.current, async (ctx) => {
      
      // Prevents Visio Online from opening hyperlinks in a new tab on click,
      // while keeping shape.hyperlinks readable in your onSelectionChanged handler!
      // ctx.document.view.disableHyperlinks = true;

      const [shapeName] = args.shapeNames;
      if (args.pageName && shapeName) {
        try {
          const links = ctx.document.pages.getItem(args.pageName).shapes.getItem(shapeName).hyperlinks.load();
          await ctx.sync();
          return links.items[0];
        } catch (err) {
          console.warn(`[DiagramFrame] unable to get shape '${shapeName}' on page '${args.pageName}': ${err.message}`);
        }
      }
    });
  }

  const deselectVisioShape = async (args: Visio.SelectionChangedEventArgs) => {
    const [shapeName] = args.shapeNames;
    try {
      await Visio.run(refSession.current, async (ctx) => {
        ctx.document.pages.getItem(args.pageName).shapes.getItem(shapeName).set({ select: false });
        await ctx.sync();
      });
    } catch (err) {
      console.warn(`[DiagramFrame] unable to deselect shape '${shapeName}' ${err.message}`);
    }
  }

  const officeExtensions = new Set([
    'doc', 'docx', 'dot', 'dotx', // Word
    'xls', 'xlsx', 'xlsm', 'xltx', 'xltm',  // Excel
    'ppt', 'pptx', 'pps', 'ppsx', 'pot', 'potx', // PowerPoint
    'pub', // Publisher
    'vsd', 'vsdx', // Visio
    'odt', 'ods', 'odp', // OpenDocument Text/Spreadsheet/Presentation
    'rtf', // Rich Text Format
    'pdf' // PDF
  ]);

  const isOfficeFileExtension = (url: string) => {
    const extension = url.split('.').pop().toLowerCase().split(/#|\?/)[0];
    return officeExtensions.has(extension);
  }

  const getURLForOfficeExtension = (url: string) => {
    const extension = url.split('.').pop().toLowerCase().split(/#|\?/)[0];
    switch(extension) {
      case 'doc':
      case 'docx':
      case 'dot':
      case 'dotx':
        return 'ms-word:ofe|u|' + url;
      case 'xls':
      case 'xlsx':
      case 'xlsm':
      case 'xltx':
      case 'xltm':
        return 'ms-excel:ofe|u|' + url;
      case 'ppt':
      case 'pptx':
      case 'pps':
      case 'ppsx':
      case 'pot':
      case 'potx':
        return 'ms-powerpoint:ofe|u|' + url;
      case 'pdf':
        return url;
      case 'default':
        return url;
    }
  }

  const onVisioSelectionChanged = async (args: Visio.SelectionChangedEventArgs) => {
    const [shapeName] = args.shapeNames;
    try {
      const { baseUrl } = Utils.splitPageUrl(refUrl.current);

      const link = await getVisioLink(args);
      if (link) {
        const parsed = Utils.parseLink(link, baseUrl, shapeName);
        if (parsed) {
          if (parsed.external) {

            let fileUrl = new URL(parsed.url);

            let bolIsOfficeFile = isOfficeFileExtension(parsed.url);
            if (bolIsOfficeFile) {

              if (props.forceOpeningOfficeFilesOnline) {
                // alert("OPEN IN WEB APP");
                fileUrl.searchParams.append('web', '1');
              } else {                
                // alert("OPEN IN CLIENT APP");
                fileUrl = new URL(getURLForOfficeExtension(parsed.url));
              }
            }

            // unfortunately, the office.js does not allow open pages in the same window. It always opens it natively in a new tab.
            // So here, the link for same tabs can only work for links to office files
            if (bolIsOfficeFile) {
              if (props.openHyperlinksInNewWindow) {
                // alert("OPEN IN NEW WINDOW");
                window.open(fileUrl, '_blank');
              }
              else {
                // alert("OPEN IN SAME WINDOW");
                document.location = fileUrl.toString();
              }
            }
          } else {
            await deselectVisioShape(args);
            await reloadEmbed({...parsed, retry: 0 });
          }
        }
      }
    } catch (err) {
      console.warn(`[DiagramFrame] unable to navigate to shape '${shapeName}' ${err.message}`);
    }
  };

  const setPage = async (startPage: string) => {
    await Visio.run(refSession.current, async ctx => {
      console.log(`[DiagramFrame] set page '${startPage}'`);

      // Prevents Visio Online from opening hyperlinks in a new tab on click,
      // while keeping shape.hyperlinks readable in your onSelectionChanged handler!
      // ctx.document.view.disableHyperlinks = true;

      try {
        ctx.document.setActivePage(startPage);
        await ctx.sync();
      } catch (err) {
        if (err.code === 'ItemNotFound') {
          throw new Error(`Unable to set active page to '${startPage}' because it is not found. Please check you have specified an existing page in the web part settings.`);
        } else {
          throw err;
        }
      }
    })
  }

  const getPage = async () => {

    
    return await Visio.run(refSession.current, async ctx => {
      const page = ctx.document.getActivePage().load('name,width,height');

      // Prevents Visio Online from opening hyperlinks in a new tab on click,
      // while keeping shape.hyperlinks readable in your onSelectionChanged handler!
      // ctx.document.view.disableHyperlinks = true;


      // 3. Register the hover highlight handlers right here while 'doc' is in scope
      /*ctx.document.onShapeMouseEnter.add(async (args: Visio.ShapeMouseEnterEventArgs) => {
        await Visio.run(refSession.current, async (hoverCtx: Visio.RequestContext) => {
          console.log("YES 1 MOUSEEVENT");
          const shape = hoverCtx.document.getActivePage().shapes.getItem(args.shapeName);
          shape.hyperlinks.load(['address', 'subAddress']);
          await hoverCtx.sync();

          // Only highlight shapes that actually have a link
          if (!shape.isNullObject && shape.hyperlinks.items.length > 0) {
            shape.view.highlight = { color: '#0078D4', width: 3 };
            await hoverCtx.sync();
          }
        });
      });*/

      /*ctx.document.onShapeMouseLeave.add(async (args: Visio.ShapeMouseLeaveEventArgs) => {
        await Visio.run(refSession.current, async (leaveCtx: Visio.RequestContext) => {
          console.log("YES 2 MOUSEEVENT");
          const shape = leaveCtx.document.getActivePage().shapes.getItem(args.shapeName);
          await leaveCtx.sync();

          if (!shape.isNullObject) {
            shape.view.highlight = null;
            await leaveCtx.sync();
          }
        });
      });*/




      await ctx.sync();
      console.log(`[DiagramFrame] get page returned '${page.name}'`);
      if ((props.maxZoom) && (page.width !== -1) && (page.height !== -1)) {
        // props.width or props.height is a string and has one of the following formats:
        // - for using 100% of widget size: "100%""
        // - for using 100% of window screen size: "100vw" or "100vh" (w for width and h for height)
        // - for using 20 cm: "20cm"
        // - for using 20 inch: "20in"
        // - for using 20 mm: "20mm"
        // - for using 20 points: "20pt"
        // - for using 20 pixel: "20px"
        let webPartWidthUnitType = -1;
        let webPartHeightUnitType = -1;
        if (props.width.length > 0) {
          webPartWidthUnitType = getSizeUnitTypeBySizeString(props.width);
        }
        if (props.height.length > 0) {
          webPartHeightUnitType = getSizeUnitTypeBySizeString(props.height);
        }

        let convertedWebPartWidth = -1;
        let convertedWebPartHeight = -1;
        convertedWebPartWidth = getNumberByWebPartPropertyString(props.width, webPartWidthUnitType);
        convertedWebPartHeight = getNumberByWebPartPropertyString(props.height, webPartHeightUnitType);
        // the zoom factor is now clear, so now it's necessary to execute another useEffect-Hook for the rendering. This happends when props.zoom is assigned.
        props.zoom = getMaxZoomFactor(convertedWebPartWidth, convertedWebPartHeight, page.width, page.height, props.widgetWidth);
        props.zoom = Math.round(props.zoom);
        setMaxZoomDynamic(props.zoom);
      } else if((!props.maxZoom) && (page.width !== -1) && (page.height !== -1)) {
        setMaxZoomDynamic(-1);
      }

      return page.name;
    })
  }

  const init = async (url: string, startPage: string, retry: number) => {
    try {
      await Visio.run(refSession.current, async (ctx) => {

        let loaded = false;
        const onVisioDocumentLoaded = async (args: Visio.DocumentLoadCompleteEventArgs) => {
          loaded = true;

          // Prevents Visio Online from opening hyperlinks in a new tab on click,
          // while keeping shape.hyperlinks readable in your onSelectionChanged handler!
          // ctx.document.view.disableHyperlinks = true;
                    
          // If Autozoom is on: 
          // Show Visio-Iframe only after the loading process is done (to prevent multiple re-renderings). This happens if Autozoom sets props.zoom to NaN.
          if (props.maxZoom && Number.isNaN(props.zoom)) {
            setIsLoading(false);
          }
          console.log(`[DiagramFrame] document loaded: ${args.success}`);
        }

        ctx.document.onDocumentLoadComplete.add(onVisioDocumentLoaded);

        await ctx.sync();

        // trying to call Visio online API before 'loaded' event results in all sort of odd errors on slow LAN
        // cna be tested by switching 'Slow 3G' for example in chrone dev tools.
        for (let i = 0; !loaded && i < 4*10; ++i) {
          await sleep(250);
        }

        if (!loaded) {
          throw new Error('Timeout while waiting for the diagram to load');
        }

        ctx.document.onDocumentLoadComplete.remove(onVisioDocumentLoaded);

        ctx.document.application.showToolbars = !props.hideToolbars;
        ctx.document.application.showBorders = !props.hideBorders;

        ctx.document.view.hideDiagramBoundary = props.hideDiagramBoundary;
        ctx.document.view.disableHyperlinks = props.disableHyperlinks;
        ctx.document.view.disablePan = props.disablePan;
        ctx.document.view.disablePanZoomWindow = props.disablePanZoomWindow;
        ctx.document.view.disableZoom = props.disableZoom;

        const defaultPage = ctx.document.getActivePage().load('name');

        if (props.enableNavigation) {
          ctx.document.onSelectionChanged.add(onVisioSelectionChanged);
        }

        await ctx.sync();


        refDefaultPageName.current[url] = defaultPage.name;

        if (startPage) {
          // A Visio online issue, depends also on the network speed, see
          // https://github.com/OfficeDev/office-js/issues/1539
          await sleep(750 * (1 + retry*2));

          console.log(`[DiagramFrame] initialize page '${startPage}'`);
          try {
            ctx.document.setActivePage(startPage);
            await ctx.sync();
          } catch (err) {
            if (err.code === 'ItemNotFound') {
              throw new Error(`Unable to set active page to '${startPage}' because it is not found. Please check you have specified an existing page in the web part settings.`);
            } else {
              throw err;
            }
          }
        }

      });
    } catch (err) {
      console.error(`[DiagramFrame] error initializing diagram ${err.message}`);
      throw new Error(`Error initializing diagram parameters. The view may be not the expected one. Please try reloading the page. ${err.message}`);
    }
  }

  const udpateBreadcrumb = (opts: { url: string, label?: string }) => {
    setBreadcrumb(oldBreadcrumb => {
      const foundIndex = oldBreadcrumb.findIndex(x => x.key === opts.url);
      const newBreadcrumb = [...oldBreadcrumb];
      if (foundIndex >= 0) {
        newBreadcrumb.splice(foundIndex);
      }
      newBreadcrumb.push({ key: opts.url, text: opts.label, onClick: () => reloadEmbed({ url: opts.url, label: opts.label, retry: 0 }) });
      return newBreadcrumb;
    });
  }

  const getMaxZoomFactor = (webPartWidthParam: number, webPartHeightParam: number, visioFileWidthParam: number, visioFileHeightParam: number,
    widgetWidthParam: number) => {
    
    const currWindowWidthInPx = windowSize[0];
    const currWindowHeightInPx = windowSize[1];

    // dpi
    const factorForPixelDensity = 96;

    const visioFileWidthInPx = visioFileWidthParam * factorForPixelDensity;
    const visioFileHeightInPx = visioFileHeightParam * factorForPixelDensity;
    
    const maxZoomX = widgetWidthParam / visioFileWidthInPx * 100;
    const maxZoomY = (currWindowHeightInPx * webPartHeightParam / 100)  / visioFileHeightInPx * 100;

    return maxZoomX > maxZoomY ? maxZoomY : maxZoomX;
  }

  // param sizeAsString expects one of the following formats:
  // - for using 100% of widget (= WebPart) size: "100%""
  // - for using 100% of window screen size: "100vw" or "100vh" (depending on width or height)
  // - for using 20 cm: "20cm"
  // - for using 20 inch: "20in"
  // - for using 20 mm: "20mm"
  // - for using 20 points: "20pt"
  // - for using 20 pixel: "20px"
  const getSizeUnitTypeBySizeString = (sizeAsString: string) => {
    
    let sizeUnitType = -1;
    if (sizeAsString.length > 2) {
      if (sizeAsString.indexOf("%") >= 0) {
        sizeUnitType = 0;
      } else if (sizeAsString.indexOf("v") >= 0) {
        sizeUnitType = 1;
      } else if (sizeAsString.indexOf("cm") >= 0) {
        sizeUnitType = 2;
      } else if (sizeAsString.indexOf("in") >= 0) {
        sizeUnitType = 3;
      } else if (sizeAsString.indexOf("mm") >= 0) {
        sizeUnitType = 4;
      } else if (sizeAsString.indexOf("pt") >= 0) {
        sizeUnitType = 5;
      } else if (sizeAsString.indexOf("px") >= 0) {
        sizeUnitType = 6;
      }
    }
    return sizeUnitType;

  } 

  // see function "getSizeUnitTypeBySizeString"
  const getNumberByWebPartPropertyString = (propertyAsString: string, sizeUnitType: number) => {
    let numberValue = -1;
    
    if ((sizeUnitType < 0) || (sizeUnitType > 6)) {
      return numberValue;
    }
    let unitSubString = "";
    switch(sizeUnitType) {
      case 0:
        unitSubString = "%";
        break;
      case 1:
        unitSubString = "v";
        break;
      case 2:
        unitSubString = "cm";
        break;
      case 3:
        unitSubString = "in";
        break;
      case 4:
        unitSubString = "mm";
        break;
      case 5:
        unitSubString = "pt";
        break;
      case 6:
        unitSubString = "px";
        break;
    }
    numberValue = Number(propertyAsString.substring(0, propertyAsString.indexOf(unitSubString)));

    return numberValue;
  }

  const reloadEmbed = async (opts: { url: string, label: string, retry: number }) => {

    setError('');
    setIsLoading(true);
    try {

      // if clicked the same URL, force reload
      const force = refUrl.current === opts.url;

      const { baseUrl: oldBaseUrl, pageName: oldPageName } = Utils.splitPageUrl(refUrl.current);
      const { baseUrl: newBaseUrl, pageName: newPageName } = Utils.splitPageUrl(opts.url);

      let reloaded = false;
      if (newBaseUrl && (oldBaseUrl !== newBaseUrl || force)) {

        let resolved = await Utils.resolveUrl(props.context, newBaseUrl);

        if (maxZoomDynamic !== -1) {
          resolved = resolved + "&wdzoom=" + maxZoomDynamic.toString();
          // wdClickOnlyHyperlinks=true causes the tooltip of the office API to remove the "STRG"-text
          if (props.enableNavigation) resolved = resolved + "&wdClickOnlyHyperlinks=true";
        }
        else if (props.zoom) {
          resolved = resolved + "&wdzoom=" + props.zoom.toString();
          if (props.enableNavigation) resolved = resolved + "&wdClickOnlyHyperlinks=true";
        }

        refContainer.current.innerHTML = '';
        refSession.current = null;

        console.log(`[DiagramFrame] loading '${newBaseUrl}#${newPageName}'`);
        // the following line creates the console-log-message: "[DiagramFrame] loading ... "
        refSession.current = new OfficeExtension.EmbeddedSession(resolved, {
          container: refContainer.current,
          height: '100%',
          width: '100%'
        });   
        
        // refSession.current.init() actually shows the image on the ui (asynchronously).
        // For the UI it creates two loading effects:
        // => 1. Loading: It shows the Image with a horizontal loading line (on the top of the image) and grey background (see image "1. Loading.jpg")
        // => 2. Loading: It shows the Image zoomed and with the office bottom frame and grey background (see image "2. Loading.jpg")
        // It creates three console-log-messages:
        // "Initializing WAC OWL bits script Doc.aspx:152:25282"
        // "WacInitializer.complete: Trying to complete initialization. Doc.aspx:152:13229"
        // "Success notification"
        await refSession.current.init();
        // init() has the following effect in the UI: The previous line above shows the image with the office outer frame and init() removes the outer frame, so
        // that the image is shown without border or any outer office frame.
        // It creates one log console-log-messages:
        // "[DiagramFrame] document loaded: true"
        await init(newBaseUrl, newPageName, opts.retry);
        reloaded = true;
        
      }

      const oldPageNameOrDefault = oldPageName || refDefaultPageName.current[oldBaseUrl];
      const newPageNameOrDefault = newPageName || refDefaultPageName.current[newBaseUrl];

      if (newPageNameOrDefault && (oldPageNameOrDefault !== newPageNameOrDefault || force)) {

        if (reloaded) {
          // Visio bug (hanging) on immediate page change with logo screen, timeout seems to help a bit
          // See https://github.com/OfficeDev/office-js/issues/1539
          // This is a heuristic workaround to eventually set the page

          let pageSet = false;
          for (let i = 0; i  < (opts.retry + 1) * 3; ++i) {

            const pageName = await getPage();
            if (pageName === newPageNameOrDefault) {
              pageSet = true;
              break;
            }

            console.warn(`[DiagramFrame] Page mismatch after ${1+i} seconds, resceduling check`);
            await sleep(1000);
          }

          if (!pageSet) {
            console.warn(`[DiagramFrame] Page mismatch, initiating reload`);
            if (opts.retry < 2) {
              reloadEmbed({...opts,  retry: opts.retry + 1});
              return;
            }

            throw new Error(`Error while loading diagram. The view may be not the expected one. Please try reloading the page.`);
          }

        } else {
          await setPage(newPageNameOrDefault);
        }
      }

      if (opts?.label && props.enableNavigation && props.enableNavigationHeader || force) {
        udpateBreadcrumb(opts);
      }

      refUrl.current = opts.url;

    } catch (err) {
      console.error(`[DiagramFrame] unable to initialize the diagram, ${err.message}`);
      setError(`${err}`);
    } finally {
      // if autozoom is on: another loading is needed, so the loading is not here finished
      if (!props.maxZoom) setIsLoading(false);
    }

  }

  React.useEffect(() => {
    
    if (refSession.current) {
            
      const timer = setTimeout(() => {
        
        reloadEmbed({ url: refUrl.current, label: undefined, retry: 0 })
      }, 750);
      return () => clearTimeout(timer);
    }
  }, [
    props.height, props.width, props.zoom,
    props.hideToolbars, props.hideBorders, props.hideDiagramBoundary,
    props.disablePan, props.disableZoom, props.disablePanZoomWindow, props.disableHyperlinks,
    props.maxZoom
  ]);

  React.useEffect(() => {
    const timer = setTimeout(() => {
      setBreadcrumb([]);
      if (props.url) {
        const opts = { url: Utils.joinPageUrl(props.url, props.startPage), label: strings.BreadcrumbStart, retry: 0 };
        udpateBreadcrumb({...opts, label: strings.BreadcrumbLoading });
        reloadEmbed(opts);
      }
    }, 750);
    return () => clearTimeout(timer);
  }, [props.url, props.startPage, props.enableNavigation, props.enableNavigationHeader, props.openHyperlinksInNewWindow, props.forceOpeningOfficeFilesOnline]);

  const [error, setError] = React.useState('');
  const [isLoading, setIsLoading] = React.useState(false);

  const [breadcrumb, setBreadcrumb] = React.useState<IBreadcrumbItem[]>([]);

  return (
    <ThemeProvider className={styles.root} style={{ height: props.height, width: props.width }} >
      {props.enableNavigation && props.enableNavigationHeader && <Stack horizontal>
        <Stack.Item grow><Breadcrumb styles={{ root: { margin: 4 } }} items={breadcrumb} /></Stack.Item>
      </Stack>
      }
      {error && <MessageBar onDismiss={() => setError('')} messageBarType={MessageBarType.severeWarning}>{error}</MessageBar>}
      {!props.url && <ErrorPlaceholder context={props.context} isReadOnly={props.isReadOnly} />}
      <Stack 
        horizontalAlign="center" 
        verticalAlign="center" 
        style={{ height: '200px', display: isLoading ? 'block': 'none' }} >
        <Spinner size={SpinnerSize.large} label={strings.BreadcrumbLoading} />
      </Stack>
      <div className={styles.diagram} ref={refContainer} style={{ opacity: isLoading ? 0: 1 }} />
      

    </ThemeProvider>
  );
}
